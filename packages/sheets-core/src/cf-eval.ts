// The evaluation of conditional formats (S17): what the rules of a sheet do to the cells that are SHOWN. No DOM. `workbook.getCfPainter(sheetId)` gives a painter; the canvas asks it once for each visible cell
// (`resolve(row, col, cell)`) and gets what to paint over the cell's own look (`CfPaint`), or nothing. Nothing is calculated for a cell nobody looks at, and nothing is written: the painter reads the sheet and the
// workbook and never changes either (a rule's formula is not a cell: it is run by the engine with the shown cell as the current one, through a runner that reads stored values, writes no cell, marks nothing in the
// formula graph and emits no event), so a rule that reads cells that are formatted by the same rule is no cycle.
//
// The reading of each kind of rule is DOCUMENTED in documentation/sheets/conditional-formatting.md; every line of it is the editor's reading and UNVERIFIED in Excel (D8). The shape of the rules is that of ECMA-376
// (CT_CfRule, CT_ColorScale, CT_DataBar, CT_IconSet, CT_Cfvo; sml.xsd is the only text of the standard on hand: clause numbers unverified).
//
// What is bounded (every number is a constant below, documented in the document above and pinned by `cfEvalDocs.test.ts`):
//   - the statistics of a rule (the sorted values of its ranges, the counts of its values, its thresholds) are made once for each (ranges, values of those ranges) by walking the STORED cells inside the ranges only, never more
//     than `MAX_CF_SCAN_CELLS`; a rule over it is not applied (`status.overScan`). The walk is CHARGED to the frame (`CF_SCAN_CELL_COST` units a cell, the clock looked at every `CF_SCAN_CHUNK` cells) and RESUMABLE: when the frame has no
//     room left it stops where it is, the cells that need it are left without CF for that frame (`status.overBudget`, `onInvalidate`) and the next frame goes on from there, so the rule is applied once the walk is complete and
//     never before. Rules with the same ranges share one walk. An edit of a cell does not start the walk again unless the cell is inside the ranges (the sheet's log of changed cells says which), and a rule whose
//     thresholds are formulas makes its thresholds again, not the walk;
//   - a frame (`begin()` to the next `begin()`) gives CF to at most `MAX_CF_CELLS_PER_RESOLVE` cells, runs at most `MAX_CF_WORK_PER_FRAME` units of work (a rule tried on a cell, a formula run: what `cf-cost.ts` estimates of it,
//     a cell walked for statistics) and takes at most `MAX_CF_FRAME_MS` by the clock the host gave (checked every `CF_CLOCK_STRIDE` steps, before each formula and every `CF_SCAN_CHUNK` cells of a walk); a cell past it gets nothing this
//     frame (`status.overBudget`) and `onInvalidate` is called once, so the host paints again: what was resolved is kept, so the next frame goes on where this one stopped. One call of the engine, and the sort of the numbers of a
//     finished walk, cannot be interrupted: the frame is over by at most one of them, and the estimate below is what keeps a formula short;
//   - a formula whose estimated cost for one cell (`cf-cost.ts`: the cells of the ranges it reads, whole columns and rows by the cells the sheet stores) is over `MAX_CF_FORMULA_COST` is not run: its rule is not applied
//     (`status.tooExpensive`), the others are, and nothing throws or repaints for it. The estimate is made again when the number of cells the sheet stores doubles or halves;
//   - the results are kept for the cells of a values generation, at most `MAX_CF_CELL_CACHE` of them (past it the cache is cleared, which costs time and never a wrong result).
// A values generation is the workbook's counter of changes of any cell of any sheet, of the sheets themselves and of the names (`_cfValuesGeneration`): any edit that could change a rule's result moves it (coarse
// and correct); the structure of the rules (`sheet.getCfVersion()`: the rules, the order of rows and columns, the heirs of deleted corners) and the day (time period rules) are keys of the cache too. Statistics are kept longer
// than results: they are of their ranges' cells only. A rule with a volatile function in a threshold (`TODAY()`, `RAND()`) makes its thresholds again for each frame (and when the day changes).

import type { SpreadsheetCfIconSet } from '@b32nio/spindle-shared/export/xlsx';
import type { Cell, CellFormat, CellStyle, Sheet } from './types';
import { CF_FORMULA_BASE_COST, CF_OVERSIZED_RANGE_CELLS, MAX_CF_FORMULA_COST, costOf, shapeOf, type FormulaShape, type SheetSize } from './cf-cost';
import { cfFormulasOf, compareCfRules, MAX_CF_AST_DEPTH, MAX_CF_AST_NODES, type CfCellRange, type CfFormula, type CfRule, type CfValue } from './conditional-format';
import type { StableFormulaNode } from './formula-parser/stable-ast';
import { compareValues, excelEqual } from './formula-parser/functions/helpers';
import { dateToSerial, serialToDate, type CalendarDate, type DateSystem } from './number-format/dates';
import { CF_BAR, CF_FILL, CF_ICON, CF_NUMBER_FORMAT, prepareCfFormat, takeCfGroups, type PreparedFormat } from './cf-style';

// ---- the bounds ------------------------------------------------------------------------------------------------------------------------------

/** Most stored cells one rule's statistics visit (the cells inside its ranges, or the stored cells tested against them, whichever is fewer). */
export const MAX_CF_SCAN_CELLS = 250_000;
/** Most cells a frame gives CF to. */
export const MAX_CF_CELLS_PER_RESOLVE = 30_000;
/** Most units of work a frame does: one for a rule tried on a cell, what `cf-cost.ts` estimates for a formula run (`CF_FORMULA_BASE_COST`, one for each node of the tree and `CF_RANGE_CELL_COST` for each cell of a range it reads), `CF_SCAN_CELL_COST` for a cell walked for statistics. */
export const MAX_CF_WORK_PER_FRAME = 500_000;
export { CF_FORMULA_BASE_COST, CF_OVERSIZED_RANGE_CELLS, CF_RANGE_CELL_COST, CF_SPAN_FACTOR, CF_UNKNOWN_SIZE, MAX_CF_FORMULA_COST } from './cf-cost';
/** Units of work for a cell walked for the statistics of a rule, and how many cells are walked between two looks at the work done and the clock (a power of two). */
export const CF_SCAN_CELL_COST = 6;
export const CF_SCAN_CHUNK = 256;
/** Most milliseconds a frame spends (by the host's clock), and how many steps (cells and rules) pass between two looks at the clock (a power of two). */
export const MAX_CF_FRAME_MS = 20;
export const CF_CLOCK_STRIDE = 32;
/** Most cell results kept for one values generation. */
export const MAX_CF_CELL_CACHE = 100_000;
/** Most numbers and counted values the finished walks of one painter hold in all (32 MB of numbers): a walk that would take it over is treated as one over `MAX_CF_SCAN_CELLS` (its rules are not applied, `status.overScan`). */
export const MAX_CF_STATS_RETAINED = 4_000_000;
/** Most characters and array elements the formulas of a rule may make in one run beyond the largest of the arguments of each call (every function result and `&` are charged: see `formula-parser/output-bound.ts`): the run that asks for more fails as `#NUM!` before the call allocates, and a rule that did is blocked as one too big. */
export const MAX_CF_RUN_OUTPUT = 200_000;
/** Most formulas a painter remembers to have been measured slow (a rebuild of the rules does not give them another run). */
export const MAX_CF_SLOW_REMEMBERED = 256;
/** A data bar's length, as a percentage of the cell's width, when the rule gives none (the defaults of CT_DataBar `minLength` and `maxLength` in sml.xsd). */
export const CF_DEFAULT_BAR_MIN = 10;
export const CF_DEFAULT_BAR_MAX = 90;
/** The width of the key of a cell in the cache (a column index is below it). */
const KEY_COLS = 65_536;

// ---- what a painter gives --------------------------------------------------------------------------------------------------------------------

/** A data bar: its length as a fraction of the cell's width (0..1) and its colour (`#rrggbb`). */
export interface CfBar {
  length: number;
  color: string;
}

/** An icon: its set and which icon of it (0 is the lowest). */
export interface CfIcon {
  set: SpreadsheetCfIconSet;
  index: number;
}

/** What to paint for one cell over its own look; every field is optional and the object is shared by every frame of a values generation (do not change it). */
export interface CfPaint {
  /** Fields to merge over the cell's style (and the style of its row or column). */
  style?: Partial<CellStyle>;
  /** The number format to show the value with, in place of the cell's. */
  format?: CellFormat;
  /** A colour scale's colour, for the background (a rule's own fill is in `style`). */
  fill?: string;
  bar?: CfBar;
  icon?: CfIcon;
  /** The value is not shown (`showValue` false of the data bar or icon set that is drawn). */
  hideText?: true;
}

/**
 * What the painter has cut: rules whose ranges hold too many cells to look at (`overScan`), cells a frame had no room for (`overBudget`: also the cells that waited for the walk of a rule's statistics to go on), formulas that failed
 * (`errors`: an error value is a false) and rules with a formula too expensive to run (`tooExpensive`, counted when a rule becomes one that is not applied). All since the painter was made.
 */
export interface CfPainterStatus {
  overScan: number;
  overBudget: number;
  errors: number;
  tooExpensive: number;
}

export interface CfPainterOptions {
  /** The date of today, for time period rules (default: the system clock). */
  now?: () => Date;
  /** A monotonic clock in milliseconds, for the deadline of a frame (default: `performance.now`, else `Date.now`). */
  clock?: () => number;
  /** Called (once for a frame) when cells were left without CF for want of time or room: the host paints again. It is called while a frame is painted: schedule the paint, do not paint in it. */
  onInvalidate?: () => void;
  /** The bounds, for a test that has no room for a big sheet (each one defaults to its constant above). A host has no reason to give them. */
  limits?: Partial<CfLimits>;
}

/** The bounds of a painter (the constants above are their defaults). */
export interface CfLimits {
  scanCells: number;
  cellsPerResolve: number;
  workPerFrame: number;
  frameMs: number;
  cellCache: number;
  statsRetained: number;
}

export interface CfPainter {
  /** A new frame: the budgets are filled again. The canvas calls it once before it resolves the cells of a frame (without one the painter works from its start, and then from the last call). */
  begin(): void;
  /** What to paint for a cell (a cell that has none, or that the frame has no room for, gives `undefined`). `cell` is the cell's content; when it is not given the painter looks it up. */
  resolve(row: number, col: number, cell?: Cell | undefined): CfPaint | undefined;
  readonly status: CfPainterStatus;
  /** A string that is different whenever what `resolve` gives could be (the rules, the cells, the day): the host paints again when it changes. */
  readonly version: string;
}

// ---- what a painter needs of its workbook ----------------------------------------------------------------------------------------------------

/** Runs the formulas of a sheet's rules: a formula as a tree in stable ids is made ready for an anchor, and run for a cell (an error is an error value, never a throw; nothing is written, marked or emitted). */
export interface CfRunner {
  /** The tree to run for the formula of a rule whose anchor is (`anchorRow`, `anchorCol`); `undefined` when a reference of it is to a line that was deleted. */
  compile(ast: StableFormulaNode, anchorRow: number, anchorCol: number): unknown;
  run(compiled: unknown, row: number, col: number): unknown;
  /** Whether the last `run` asked for more room than a run has (`MAX_CF_RUN_OUTPUT`): it failed as `#NUM!` and the rule that asked is too big to run. */
  overRoom(): boolean;
}

export interface CfHost {
  sheet: Sheet;
  /** A number that is different after any change of a cell, a sheet, a name, the rules of any sheet or the order of its rows and columns (built from counters and identities: it allocates nothing, but it is one pass over the sheets: it is asked once for a frame). */
  generation(): number;
  /** A number that is different after a change of the names or the sheets (what a runner is made from). */
  epoch(): number;
  dateSystem(): DateSystem;
  /** The runner for the current names and sheets. */
  runner(): CfRunner;
  /** Whether the formula (or a name it uses) calls a function whose result differs by nature from one calculation to the next. */
  isVolatile(ast: StableFormulaNode): boolean;
}

// ---- the rules made ready --------------------------------------------------------------------------------------------------------------------

interface Compiled {
  node: unknown;
  /** What the formula reads (the cost is made again from it when the sheet's size changes). */
  shape: FormulaShape;
  /** The units of work one run of it costs now (`costOf`). */
  cost: number;
}

/** What a walk of a rule's ranges found (shared by every rule that has the ranges). */
interface Walked {
  /** The numeric values of the rule's cells, ascending. */
  sorted: Float64Array;
  mean: number;
  /** The sample standard deviation (n - 1); 0 for fewer than two values. */
  sd: number;
  /** How many cells hold each value (numbers by value, text without case, booleans), for the rules about repeats. */
  counts?: Map<string, number>;
}

/** The statistics of a rule: what was walked, and the numbers its thresholds are (a colour scale's stops, a data bar's two ends, an icon set's thresholds), `undefined` for one that is not a number. */
interface Stats extends Walked {
  thresholds?: Array<number | undefined>;
}

/**
 * The walk of the ranges of one or more rules for their statistics: begun, resumed frame after frame while it is `walking`, and done when `walked` is there (or `over`: more cells than `scanCells`). `at` is the sheet's
 * clock (`getCellsVersion`) of the cells it has seen, so an edit that is not inside `ranges` does not make it again.
 */
interface Scan {
  ranges: CfCellRange[];
  box: CfCellRange;
  counts: boolean;
  at: number;
  walker: CellWalker;
  numbers: number[];
  repeats: Map<string, number> | undefined;
  walked: Walked | undefined;
  over: boolean;
  /** What it holds (numbers and counted values), for the painter's total. */
  retained: number;
}

interface Prepared {
  rule: CfRule;
  ranges: CfCellRange[];
  box: CfCellRange;
  anchorRow: number;
  anchorCol: number;
  format: PreparedFormat | undefined;
  formulas: Map<CfFormula, Compiled>;
  volatile: boolean;
  /** A formula of it costs more than a run may (`MAX_CF_FORMULA_COST`), or a run of one took longer than a frame may: the rule is not applied. */
  blocked: boolean;
  /** A run of a formula of it was measured over what a frame may take (the estimate was too low): it stays blocked, and a rebuild of the rules finds it again by its text (`slowKeys`). */
  slow: boolean;
  /** Its thresholds are formulas (the numbers they give are made again when anything changed). */
  formulaThresholds: boolean;
  /** The walk `stats` was made from (a rule over the bound has `scan.over` and no stats), the values generation and the volatile epoch the thresholds are of. */
  statsScan: Scan | undefined;
  statsGen: number;
  statsEpoch: number;
  stats: Stats | undefined;
}

/** The marker of a cell that has no CF (cached, so it is not worked out again), and of a cell the frame ran out of room for. */
const NONE: CfPaint = Object.freeze({});
const ABORT: CfPaint = Object.freeze({});
/** What the statistics of a rule are while their walk is not done: the frame ran out, the cell has to wait. */
const PENDING = Symbol('pending');

/** The error values of the engine: a formula that gives one of them is an error (and false). */
export const CF_ERROR_VALUES: ReadonlySet<string> = new Set(['#REF!', '#VALUE!', '#DIV/0!', '#NUM!', '#N/A', '#NAME?', '#NULL!', '#CIRCULAR!']);
const isError = (v: unknown): boolean => typeof v === 'string' && CF_ERROR_VALUES.has(v);
const isNumber = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);

/** The key that tells when what the formulas cost has to be worked out again: the sizes of the sheet in powers of two. */
const bucketOf = (size: SheetSize): string => `${Math.ceil(Math.log2(size.stored + 1))}|${Math.ceil(Math.log2(size.rows + 1))}|${Math.ceil(Math.log2(size.cols + 1))}`;

/** The monotonic clock of the platform (a function of its own, so a test can give another). */
const defaultClock = (): number => performance.now();

/** What identifies a rule's formulas across a rebuild of the rules: its id, its anchor and the text of its trees (a rule another formula was given is another one). */
const slowKeyOf = (rule: CfRule, anchor: { row: number; col: number }): string => `${rule.id}|${anchor.row},${anchor.col}|${JSON.stringify(cfFormulasOf(rule).map((f) => f.ast))}`;

/** Whether the cell is in one of the ranges. */
function inRanges(ranges: readonly CfCellRange[], row: number, col: number): boolean {
  for (const r of ranges) if (row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol) return true;
  return false;
}

/** The number of nodes and the depth of a tree, stopping once either is over its bound (the evaluator is not given a tree the sanitizer would not keep). */
function treeCost(node: StableFormulaNode): { nodes: number; ok: boolean } {
  let nodes = 0;
  let ok = true;
  const visit = (n: StableFormulaNode, depth: number): void => {
    if (!ok) return;
    if (++nodes > MAX_CF_AST_NODES || depth > MAX_CF_AST_DEPTH) {
      ok = false;
      return;
    }
    n.args?.forEach((a) => visit(a, depth + 1));
    if (n.left) visit(n.left, depth + 1);
    if (n.right) visit(n.right, depth + 1);
  };
  visit(node, 1);
  return { nodes, ok };
}

/** The text of a value for a text rule: text as it is, a number or a boolean as the engine writes it, nothing for a blank. */
const textOf = (v: unknown): string => (v === null || v === undefined ? '' : typeof v === 'string' ? v : String(v));

/** The value at a fraction `p` (0..1) of the ascending `sorted` (linear between the two nearest: PERCENTILE.INC's reading). */
function percentile(sorted: Float64Array, p: number): number {
  const rank = Math.min(1, Math.max(0, p)) * (sorted.length - 1);
  const lo = Math.floor(rank);
  const hi = Math.min(sorted.length - 1, lo + 1);
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (rank - lo);
}

/** The key two cells share when their values count as the same for the rules about repeats: numbers by value, text without regard to case, booleans; `undefined` for a blank (which is not counted). */
function repeatKey(v: unknown): string | undefined {
  if (typeof v === 'number') return Number.isFinite(v) ? `n${v}` : undefined;
  if (typeof v === 'string') return v === '' ? undefined : `s${v.toLowerCase()}`;
  if (typeof v === 'boolean') return `b${v}`;
  return undefined;
}

/** `rgb` of `#rrggbb` as three numbers; `undefined` for anything else. */
function rgbOf(color: string): [number, number, number] | undefined {
  const m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  return m === null ? undefined : [parseInt(m[1], 16), parseInt(m[2], 16), parseInt(m[3], 16)];
}

/** The colour at `t` (0..1) between two `#rrggbb` colours, by linear steps in each of red, green and blue. */
export function mixColors(from: string, to: string, t: number): string {
  const a = rgbOf(from);
  const b = rgbOf(to);
  if (a === undefined || b === undefined) return t < 0.5 ? from : to;
  const hex = (i: number): string => Math.round(a[i] + (b[i] - a[i]) * t).toString(16).padStart(2, '0');
  return `#${hex(0)}${hex(1)}${hex(2)}`;
}

/** How far `value` is from `from` towards `to` (`from` below `to`), as a fraction: a span that overflows, 1e308 over -1e308, is Infinity, so the halves of its ends are used (the same fraction). */
function fractionBetween(value: number, from: number, to: number): number {
  return Number.isFinite(to - from) ? (value - from) / (to - from) : (value / 2 - from / 2) / (to / 2 - from / 2);
}

/**
 * The colour of a colour scale at `value`: `stops` are the stops' numbers and colours, lowest first; a value at or below the first has its colour and a value at or above the last has the last's. Stops that
 * are not in order (a threshold the data put under the one before) are made so by taking the highest so far.
 */
export function scaleColor(value: number, stops: ReadonlyArray<{ at: number; color: string }>): string {
  const last = stops.length - 1;
  let prev = stops[0].at;
  if (value <= prev) return stops[0].color;
  for (let i = 1; i <= last; i++) {
    const at = Math.max(prev, stops[i].at);
    if (value < at) return mixColors(stops[i - 1].color, stops[i].color, fractionBetween(value, prev, at));
    prev = at;
  }
  return stops[last].color;
}

// ---- the painter -----------------------------------------------------------------------------------------------------------------------------

class Painter implements CfPainter {
  readonly status: CfPainterStatus = { overScan: 0, overBudget: 0, errors: 0, tooExpensive: 0 };
  private readonly clock: () => number;
  private readonly now: () => Date;
  private readonly onInvalidate: (() => void) | undefined;
  private readonly limits: CfLimits;

  // what the results are kept for
  private cfv = '';
  private epoch = -1;
  private gen = -1;
  private today = NaN;
  private rules: Prepared[] = [];
  private runner: CfRunner | undefined;
  private cache = new Map<number, CfPaint>();
  private hasVolatile = false;
  private hasTime = false;
  // the walks of the rules' ranges for their statistics, by ranges (kept while the cells inside the ranges are as they were), what they hold in all, and how big the sheet was when the rules were priced
  private scans = new Map<string, Scan>();
  private retained = 0;
  private bucket = '';
  /** Whether a formula of a rule reads a whole column or row, an oversized range or a range only known when it runs: then its cost depends on the used extent of the sheet, which is looked for (one pass over the cells). */
  private needsExtent = false;
  /** The formulas (rule, anchor and text) a run of which was measured slow, oldest first, at most `MAX_CF_SLOW_REMEMBERED`: they live as long as the painter, not as long as a build of the rules. */
  private slowKeys = new Set<string>();
  /** Counts the frames (and days) after which the thresholds of a rule with a volatile function are made again. */
  private volatileEpoch = 0;

  // the frame
  private started = false;
  /** Whether the generation was asked for at the start of this frame (`begin()`): a frame is one synchronous paint, so the sheet does not change inside it and its cells are not asked again. */
  private framed = false;
  private frameAt = 0;
  private cells = 0;
  private work = 0;
  private ticks = 0;
  private cut = false;
  private notified = false;
  private incomplete = false;

  // the cell being worked out
  private paint: CfPaint | undefined;
  private taken = 0;

  constructor(
    private readonly host: CfHost,
    options: CfPainterOptions
  ) {
    this.clock = options.clock ?? defaultClock;
    this.now = options.now ?? (() => new Date());
    this.onInvalidate = options.onInvalidate;
    this.limits = { scanCells: MAX_CF_SCAN_CELLS, cellsPerResolve: MAX_CF_CELLS_PER_RESOLVE, workPerFrame: MAX_CF_WORK_PER_FRAME, frameMs: MAX_CF_FRAME_MS, cellCache: MAX_CF_CELL_CACHE, statsRetained: MAX_CF_STATS_RETAINED, ...options.limits };
  }

  get version(): string {
    this.validate();
    return `${this.cfv}|${this.epoch}|${this.gen}|${this.today}`;
  }

  begin(): void {
    this.started = true;
    this.frameAt = this.clock();
    this.cells = 0;
    this.work = 0;
    this.ticks = 0;
    this.cut = false;
    this.notified = false;
    const continuing = this.incomplete;
    this.incomplete = false;
    this.validate();
    this.framed = true;
    // (the day: asked once for a frame, as only a rule about time needs it)
    if (this.hasTime) {
      const today = this.todaySerial();
      if (!Object.is(today, this.today)) {
        this.today = today;
        this.cache.clear();
        // (a threshold made from the day, `TODAY()`, is another one)
        this.volatileEpoch++;
      }
    }
    // (a rule with a volatile function gives a new result for a new frame, and new thresholds; a frame that goes on where a cut one stopped keeps what that one made)
    if (this.hasVolatile && !continuing) {
      this.cache.clear();
      this.volatileEpoch++;
    }
  }

  resolve(row: number, col: number, cell?: Cell): CfPaint | undefined {
    if (!this.started) {
      this.begin();
      // (without a frame of the host's there is nothing that says when the sheet changed: each cell asks)
      this.framed = false;
    }
    if (!this.framed) this.validate();
    if (this.rules.length === 0) return undefined;
    const key = row * KEY_COLS + col;
    const hit = this.cache.get(key);
    if (hit !== undefined) return hit === NONE ? undefined : hit;
    if (!this.admit()) return undefined;
    const content = cell ?? this.host.sheet.getCell(row, col);
    const made = this.compute(row, col, content?.value);
    if (made === ABORT) return this.skip();
    if (this.cache.size >= this.limits.cellCache) this.cache.clear();
    this.cache.set(key, made);
    return made === NONE ? undefined : made;
  }

  // ---- what the results are kept for ----

  /**
   * Bring the rules and the results up to date with the sheet and the workbook. The generation (one number, asked once for a frame: it is one pass over the sheets, made of counters and identities, nothing is built) says whether anything moved;
   * when it has, another structure of the sheet's rules or another set of names makes the rules again, and another generation alone forgets the results.
   */
  private validate(): void {
    const gen = this.host.generation();
    if (gen === this.gen) return;
    const cfv = this.host.sheet.getCfVersion();
    const epoch = this.host.epoch();
    this.gen = gen;
    const places = cfv !== this.cfv;
    const names = epoch !== this.epoch;
    this.cfv = cfv;
    this.epoch = epoch;
    if (places) {
      // (other rules, other places: what was walked is not known to be what the new rules need)
      this.scans.clear();
      this.retained = 0;
    } else this.refreshScans();
    // (other names or sheets make the formulas again, not the walks: they are of the cells inside the ranges)
    if (places || names) this.rebuild();
    else this.reprice();
    this.cache.clear();
  }

  /** The clock of the sheet's cells, `0` for a sheet that has none (a stub of a test: then nothing is known to be unchanged). */
  private cellsVersion(): number | undefined {
    return this.host.sheet.getCellsVersion?.();
  }

  /**
   * After a change that is not of the rules: the walks whose ranges hold none of the cells that changed since they were made stay (their statistics are still right), the others go. A walk is told apart from an edit
   * elsewhere by the sheet's log of changed cells (`getCellChangesSince`); a sheet that has none, or whose log does not reach back, drops them all.
   */
  private refreshScans(): void {
    if (this.scans.size === 0) return;
    const sheet = this.host.sheet;
    const now = this.cellsVersion();
    const logs = new Map<number, Array<[number, number]> | undefined>();
    for (const [key, scan] of this.scans) {
      if (scan.at === now) continue;
      if (!logs.has(scan.at)) logs.set(scan.at, now === undefined ? undefined : sheet.getCellChangesSince?.(scan.at));
      const changed = logs.get(scan.at);
      if (changed === undefined || changed.some(([row, col]) => row >= scan.box.startRow && row <= scan.box.endRow && col >= scan.box.startCol && col <= scan.box.endCol && inRanges(scan.ranges, row, col))) this.drop(key, scan);
      else scan.at = now as number;
    }
  }

  /** Forget a walk (and what it holds). */
  private drop(key: string, scan: Scan): void {
    this.scans.delete(key);
    this.retained -= scan.retained;
    for (const p of this.rules) {
      if (p.statsScan === scan) {
        p.statsScan = undefined;
        p.stats = undefined;
      }
    }
  }

  /**
   * Make the cost of the rules' formulas again when the number of cells the sheet stores has doubled or halved since (a formula that reads a whole column costs what the column holds): a rule that has become too
   * expensive is not applied, and one that has become cheap is.
   */
  private reprice(): void {
    const size = this.sizeNow();
    const bucket = bucketOf(size);
    if (bucket === this.bucket) return;
    this.bucket = bucket;
    for (const p of this.rules) {
      const was = p.blocked;
      this.price(p, size);
      if (p.blocked && !was) this.status.tooExpensive++;
    }
  }

  /** The size of the sheet the cost of the formulas depends on; the used extent is looked for only when a formula needs it (one pass over the stored cells, as the engine's own read of a whole column makes). */
  private sizeNow(): SheetSize {
    const sheet = this.host.sheet;
    const size: SheetSize = { stored: sheet.cells.size, rows: 0, cols: 0 };
    if (!this.needsExtent) return size;
    for (const [row, col, cell] of sheet.entries()) {
      if (cell.value == null && !cell.formula) continue;
      if (row + 1 > size.rows) size.rows = row + 1;
      if (col + 1 > size.cols) size.cols = col + 1;
    }
    return size;
  }

  /** The cost of each formula of the rule on the sheet as it is, and whether any is over what a run may cost (or a run of one was measured over what a frame may take). */
  private price(p: Prepared, size: SheetSize): void {
    let blocked = p.slow;
    for (const compiled of p.formulas.values()) {
      compiled.cost = costOf(compiled.shape, size);
      if (compiled.cost > MAX_CF_FORMULA_COST) blocked = true;
    }
    p.blocked = blocked;
  }

  private rebuild(): void {
    const { sheet } = this.host;
    this.runner = this.host.runner();
    this.hasVolatile = false;
    this.hasTime = false;
    this.rules = [];
    const resolved = [...sheet.getConditionalFormats()].sort((a, b) => compareCfRules(a.rule, b.rule));
    this.needsExtent = false;
    for (const { rule, ranges, anchor } of resolved) {
      const made = this.prepare(rule, ranges, anchor);
      if (made === undefined) continue;
      this.rules.push(made);
      if (made.volatile) this.hasVolatile = true;
      if (rule.kind === 'timePeriod') this.hasTime = true;
    }
    // (what the formulas cost is worked out once for all the rules: the used extent is one pass over the cells)
    const size = this.sizeNow();
    this.bucket = bucketOf(size);
    for (const p of this.rules) {
      this.price(p, size);
      if (p.blocked) this.status.tooExpensive++;
    }
  }

  /** A rule made ready, or `undefined` for one that is not applied: a kind the editor does not model, a formula without a tree, a tree over the bounds or one with a reference to a deleted line. */
  private prepare(rule: CfRule, ranges: CfCellRange[], anchor: { row: number; col: number }): Prepared | undefined {
    if (rule.kind === 'opaque') return undefined;
    const box: CfCellRange = { startRow: ranges[0].startRow, startCol: ranges[0].startCol, endRow: ranges[0].endRow, endCol: ranges[0].endCol };
    for (const r of ranges) {
      box.startRow = Math.min(box.startRow, r.startRow);
      box.startCol = Math.min(box.startCol, r.startCol);
      box.endRow = Math.max(box.endRow, r.endRow);
      box.endCol = Math.max(box.endCol, r.endCol);
    }
    const prepared: Prepared = {
      rule,
      ranges,
      box,
      anchorRow: anchor.row,
      anchorCol: anchor.col,
      format: rule.format === undefined ? undefined : prepareCfFormat(rule.format),
      formulas: new Map(),
      volatile: false,
      blocked: false,
      slow: this.slowKeys.size > 0 && this.slowKeys.has(slowKeyOf(rule, anchor)),
      formulaThresholds: (thresholdsOf(rule) ?? []).some((v) => v.type === 'formula'),
      statsScan: undefined,
      statsGen: -1,
      statsEpoch: -1,
      stats: undefined,
    };
    for (const f of cfFormulasOf(rule)) {
      if (f.ast === undefined) return undefined;
      const { nodes, ok } = treeCost(f.ast);
      if (!ok) {
        this.status.errors++;
        return undefined;
      }
      const node = (this.runner as CfRunner).compile(f.ast, prepared.anchorRow, prepared.anchorCol);
      if (node === undefined) return undefined;
      // (what the formula reads, for the cost: the cells of its ranges for the first and the last cell of the rule)
      const shape = shapeOf(node, { row: box.startRow, col: box.startCol }, { row: box.endRow, col: box.endCol });
      prepared.formulas.set(f, { node, shape, cost: CF_FORMULA_BASE_COST + nodes });
      if (shape.unbounded > 0 || shape.ranges.some((r) => r.whole || r.area > CF_OVERSIZED_RANGE_CELLS)) this.needsExtent = true;
      if (this.host.isVolatile(f.ast)) prepared.volatile = true;
    }
    return prepared;
  }

  private todaySerial(): number {
    const d = this.now();
    return dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate(), this.host.dateSystem()) ?? NaN;
  }

  // ---- the frame ----

  /** Whether the frame has room for one more cell; when it has not, the cell is counted and the host is told once. */
  private admit(): boolean {
    if (!this.cut) {
      if (this.cells >= this.limits.cellsPerResolve || this.work >= this.limits.workPerFrame) this.cut = true;
      else if ((++this.ticks & (CF_CLOCK_STRIDE - 1)) === 0 && this.clock() - this.frameAt > this.limits.frameMs) this.cut = true;
    }
    if (this.cut) {
      this.skip();
      return false;
    }
    this.cells++;
    return true;
  }

  /** A cell the frame had no room for: counted, and the host is asked to paint again (once for a frame). */
  private skip(): undefined {
    this.cut = true;
    this.incomplete = true;
    this.status.overBudget++;
    if (!this.notified) {
      this.notified = true;
      this.onInvalidate?.();
    }
    return undefined;
  }

  /** Charge `units` of work to the frame; whether it has room left (and the clock, every `CF_CLOCK_STRIDE` steps). */
  private spend(units: number): boolean {
    this.work += units;
    if (this.work > this.limits.workPerFrame) return false;
    return (++this.ticks & (CF_CLOCK_STRIDE - 1)) !== 0 || this.clock() - this.frameAt <= this.limits.frameMs;
  }

  // ---- one cell ----

  /** What the rules do to one cell: the paint, `NONE` when no rule does anything, `ABORT` when the frame ran out before the rules were done (nothing is kept then). */
  private compute(row: number, col: number, value: unknown): CfPaint {
    this.paint = undefined;
    this.taken = 0;
    for (const p of this.rules) {
      const { box } = p;
      if (p.blocked || row < box.startRow || row > box.endRow || col < box.startCol || col > box.endCol || !inRanges(p.ranges, row, col)) continue;
      if (!this.spend(1)) return ABORT;
      let applied: boolean | undefined;
      try {
        applied = this.apply(p, row, col, value);
      } catch {
        // (a rule must never reach the canvas with an exception: one that throws does not apply, is not tried again, and is counted once)
        if (!p.blocked) {
          p.blocked = true;
          this.status.errors++;
        }
        continue;
      }
      if (applied === undefined) return ABORT;
      if (applied && p.rule.stopIfTrue === true) break;
    }
    const made = this.paint;
    this.paint = undefined;
    return made ?? NONE;
  }

  /** The paint being made (made on the first need). */
  private target(): CfPaint {
    return (this.paint ??= {});
  }

  /** Lay a rule's format under what is already taken: the groups no rule of a higher priority has. */
  private takeFormat(format: PreparedFormat | undefined): void {
    if (format === undefined) return;
    const free = format.mask & ~this.taken;
    if (free === 0) return;
    const paint = this.target();
    if (free & ~CF_NUMBER_FORMAT) {
      paint.style ??= {};
      this.taken |= takeCfGroups(paint.style, format, this.taken);
    }
    if ((free & CF_NUMBER_FORMAT) !== 0 && format.format !== undefined) {
      paint.format = format.format;
      this.taken |= CF_NUMBER_FORMAT;
    }
  }

  /** Whether the rule is true of the cell (it formats it, and `stopIfTrue` stops the rules after it); `undefined` when the frame ran out. */
  private apply(p: Prepared, row: number, col: number, value: unknown): boolean | undefined {
    const rule = p.rule;
    switch (rule.kind) {
      case 'colorScale':
      case 'dataBar':
      case 'iconSet':
        return this.overlay(p, value);
      default: {
        const truth = this.truth(p, row, col, value);
        if (truth === true) this.takeFormat(p.format);
        return truth;
      }
    }
  }

  // ---- the rules that are true or false of a cell ----

  private truth(p: Prepared, row: number, col: number, value: unknown): boolean | undefined {
    const rule = p.rule;
    switch (rule.kind) {
      case 'cellIs': {
        const a = this.run(p, rule.formulas[0], row, col);
        if (a === undefined) return undefined;
        const b = rule.formulas.length > 1 ? this.run(p, rule.formulas[1], row, col) : null;
        if (b === undefined) return undefined;
        // (an error, the cell's or an operand's, matches no comparison: it has no place in the order of values)
        return isError(value) || isError(a) || isError(b) ? false : compareWith(rule.operator, value, a, b);
      }
      case 'expression': {
        const result = this.run(p, rule.formula, row, col);
        return result === undefined ? undefined : truthy(result);
      }
      case 'top10':
        return this.topOrBottom(p, value);
      case 'aboveAverage':
        return this.aboveAverage(p, value);
      case 'duplicateValues': {
        const key = repeatKey(value);
        if (key === undefined) return false;
        const stats = this.statsOf(p);
        if (stats === PENDING) return undefined;
        const n = stats?.counts?.get(key);
        return n === undefined ? false : rule.unique === true ? n === 1 : n > 1;
      }
      case 'containsText': {
        const text = textOf(value).toLowerCase();
        const needle = rule.text.toLowerCase();
        // (the file's own formulas are NOT(ISERROR(SEARCH())) and its opposite: an error cell is not text to find anything in, so it does not contain the text, begin or end with it)
        if (isError(value)) return rule.match === 'notContains';
        switch (rule.match) {
          case 'contains':
            return text.includes(needle);
          case 'notContains':
            return !text.includes(needle);
          case 'beginsWith':
            return text.startsWith(needle);
          default:
            return text.endsWith(needle);
        }
      }
      default:
        return this.timePeriod((rule as Extract<CfRule, { kind: 'timePeriod' }>).period, value);
    }
  }

  /** The value of one formula of the rule for the cell; `undefined` when the frame ran out. An error is an error value (and counted). */
  private run(p: Prepared, formula: CfFormula, row: number, col: number): unknown {
    const compiled = p.formulas.get(formula) as Compiled;
    // (a formula can take long: the clock is looked at for each one, not every few steps)
    this.work += compiled.cost;
    if (this.work > this.limits.workPerFrame || this.clock() - this.frameAt > this.limits.frameMs) return undefined;
    const began = this.clock();
    const result = (this.runner as CfRunner).run(compiled.node, row, col);
    // (the estimate was too low: a run that took more than a frame, or asked for more room than a run has, is not made again, for this cell or any other)
    if ((this.clock() - began > this.limits.frameMs || (this.runner as CfRunner).overRoom()) && !p.slow) {
      p.slow = true;
      p.blocked = true;
      this.slowKeys.add(slowKeyOf(p.rule, { row: p.anchorRow, col: p.anchorCol }));
      if (this.slowKeys.size > MAX_CF_SLOW_REMEMBERED) this.slowKeys.delete(this.slowKeys.values().next().value as string);
      this.status.tooExpensive++;
    }
    if (isError(result)) this.status.errors++;
    return result === undefined ? null : result;
  }

  private topOrBottom(p: Prepared, value: unknown): boolean | undefined {
    const rule = p.rule as Extract<CfRule, { kind: 'top10' }>;
    if (!isNumber(value)) return false;
    const stats = this.statsOf(p);
    if (stats === PENDING) return undefined;
    if (stats === undefined || stats.sorted.length === 0) return false;
    const n = stats.sorted.length;
    // (a percentage of the count, rounded down, and at least one; a rank over the count is all of them)
    const k = Math.min(n, rule.percent === true ? Math.max(1, Math.floor((n * rule.rank) / 100)) : rule.rank);
    return rule.bottom === true ? value <= stats.sorted[k - 1] : value >= stats.sorted[n - k];
  }

  private aboveAverage(p: Prepared, value: unknown): boolean | undefined {
    const rule = p.rule as Extract<CfRule, { kind: 'aboveAverage' }>;
    if (!isNumber(value)) return false;
    const stats = this.statsOf(p);
    if (stats === PENDING) return undefined;
    if (stats === undefined || stats.sorted.length === 0) return false;
    const edge = (rule.stdDev ?? 0) * stats.sd;
    const equal = rule.equalAverage === true;
    // (the mean of 0.1, 0.2 and 0.3 is 0.20000000000000004: a value within a relative tolerance of the line is on it)
    const line = rule.below === true ? stats.mean - edge : stats.mean + edge;
    const on = Math.abs(value - line) <= Math.max(Math.abs(line), Math.abs(value)) * 1e-12;
    if (on) return equal;
    return rule.below === true ? value < line : value > line;
  }

  private timePeriod(period: string, value: unknown): boolean {
    if (!isNumber(value) || Number.isNaN(this.today)) return false;
    const day = Math.floor(value);
    const system = this.host.dateSystem();
    const today = this.today;
    switch (period) {
      case 'today':
        return day === today;
      case 'yesterday':
        return day === today - 1;
      case 'tomorrow':
        return day === today + 1;
      case 'last7Days':
        return day >= today - 6 && day <= today;
      case 'thisMonth':
      case 'lastMonth':
      case 'nextMonth': {
        // (today is a date of the system: `todaySerial` made it from one)
        const a = serialToDate(day, system);
        const b = serialToDate(today, system) as CalendarDate;
        if (a === null) return false;
        const shift = period === 'thisMonth' ? 0 : period === 'lastMonth' ? -1 : 1;
        return a.year * 12 + a.month === b.year * 12 + b.month + shift;
      }
      default: {
        // (weeks begin on Sunday)
        const t = serialToDate(today, system) as CalendarDate;
        const start = today - t.weekday + (period === 'thisWeek' ? 0 : period === 'lastWeek' ? -7 : 7);
        return day >= start && day <= start + 6;
      }
    }
  }

  // ---- the rules that draw ----

  /** A colour scale, a data bar or an icon set for the cell; true when the rule applies (the cell is a number and the rule has what it needs). `undefined` when the frame ran out. */
  private overlay(p: Prepared, value: unknown): boolean | undefined {
    if (!isNumber(value)) return false;
    const stats = this.statsOf(p);
    if (stats === PENDING) return undefined;
    const at = stats?.thresholds;
    if (at === undefined) return false;
    const rule = p.rule;
    if (rule.kind === 'colorScale') {
      const stops: Array<{ at: number; color: string }> = [];
      for (let i = 0; i < rule.stops.length; i++) {
        const n = at[i];
        if (n === undefined) return false;
        stops.push({ at: n, color: rule.stops[i].color });
      }
      if ((this.taken & CF_FILL) === 0) {
        this.target().fill = scaleColor(value, stops);
        this.taken |= CF_FILL;
      }
      return true;
    }
    if (rule.kind === 'dataBar') {
      const [lo, hi] = [at[0], at[1]];
      if (lo === undefined || hi === undefined) return false;
      if ((this.taken & CF_BAR) === 0) {
        const [minLength, maxLength] = [rule.minLength ?? CF_DEFAULT_BAR_MIN, rule.maxLength ?? CF_DEFAULT_BAR_MAX];
        // (between the two ends; a value past one is cut to it; when the ends are the same the bar is the longest)
        const t = hi <= lo ? 1 : Math.min(1, Math.max(0, fractionBetween(value, lo, hi)));
        const paint = this.target();
        paint.bar = { length: (minLength + (maxLength - minLength) * t) / 100, color: rule.color };
        if (rule.showValue === false) paint.hideText = true;
        this.taken |= CF_BAR;
      }
      return true;
    }
    // (the rule is an icon set: the other two kinds are done)
    const icons = rule as Extract<CfRule, { kind: 'iconSet' }>;
    const size = icons.thresholds.length;
    if ((this.taken & CF_ICON) === 0) {
      // (the highest threshold the value reaches; the first threshold is the lowest icon whatever the value is)
      let index = 0;
      for (let i = 1; i < size; i++) {
        const n = at[i];
        if (n === undefined) return false;
        if (icons.thresholds[i].gte === false ? value > n : value >= n) index = i;
      }
      const paint = this.target();
      paint.icon = { set: icons.iconSet, index: icons.reverse === true ? size - 1 - index : index };
      if (icons.showValue === false) paint.hideText = true;
      this.taken |= CF_ICON;
    }
    return true;
  }

  // ---- statistics ----

  /**
   * The statistics of a rule (the walk of its ranges, made once for all the rules that have them, and its thresholds); `undefined` for a rule with nothing to count or over the scan bound, `PENDING` while the walk is not
   * done: the frame goes on with it as far as it has room, and the cell that asked waits for the next one (the rule is not applied before its statistics are complete).
   */
  private statsOf(p: Prepared): Stats | undefined | typeof PENDING {
    const scan = this.scanOf(p);
    if (scan.walked === undefined && !scan.over && !this.advance(scan)) return PENDING;
    if (scan.over) {
      // (counted once for the rule and the walk, not for each cell)
      if (p.statsScan !== scan) {
        p.statsScan = scan;
        p.stats = undefined;
        this.status.overScan++;
      }
      return undefined;
    }
    // (the thresholds are made again when a formula of them could give another number: any change, and a new frame for a volatile one)
    const epoch = p.volatile ? this.volatileEpoch : 0;
    if (p.statsScan === scan && (!p.formulaThresholds || p.statsGen === this.gen) && p.statsEpoch === epoch) return p.stats;
    p.statsScan = scan;
    p.statsGen = this.gen;
    p.statsEpoch = epoch;
    p.stats = this.statsFrom(p, scan.walked as Walked);
    return p.stats;
  }

  /** The walk of a rule's ranges: the one made already for these ranges, or a new one. */
  private scanOf(p: Prepared): Scan {
    const counts = p.rule.kind === 'duplicateValues';
    const key = `${counts ? 'c' : 'n'}|${p.ranges.map((r) => `${r.startRow},${r.startCol},${r.endRow},${r.endCol}`).join(';')}`;
    const known = this.scans.get(key);
    if (known !== undefined) return known;
    const numbers: number[] = [];
    const repeats = counts ? new Map<string, number>() : undefined;
    const walker = new CellWalker(this.host.sheet, p.ranges, this.limits.scanCells, (value) => {
      if (repeats !== undefined) {
        const k = repeatKey(value);
        if (k !== undefined) repeats.set(k, (repeats.get(k) ?? 0) + 1);
      } else if (isNumber(value)) numbers.push(value);
    });
    const scan: Scan = { ranges: p.ranges, box: p.box, counts, at: this.cellsVersion() ?? 0, walker, numbers, repeats, walked: undefined, over: false, retained: 0 };
    this.scans.set(key, scan);
    return scan;
  }

  /** Charge `cells` walked to the frame; whether it has room for more (the work done, and the clock). */
  private chargeScan(cells: number): boolean {
    this.work += cells * CF_SCAN_CELL_COST;
    return this.work <= this.limits.workPerFrame && this.clock() - this.frameAt <= this.limits.frameMs;
  }

  /** Walk on as far as the frame has room; whether the walk is done now (it holds its result, or it was over the bound). */
  private advance(scan: Scan): boolean {
    const result = scan.walker.step((cells) => this.chargeScan(cells));
    if (result === 'more') return false;
    if (result === 'over') {
      scan.over = true;
      scan.numbers = [];
      scan.repeats = undefined;
      return true;
    }
    // (a finished walk is kept while the cells inside its ranges are as they were; what the painter keeps in all is bounded, and a walk that would not fit is treated as one over the bound: its rules are not applied)
    const size = scan.numbers.length + (scan.repeats?.size ?? 0);
    if (this.retained + size > this.limits.statsRetained) {
      scan.over = true;
      scan.numbers = [];
      scan.repeats = undefined;
      return true;
    }
    const sorted = Float64Array.from(scan.numbers).sort();
    let sum = 0;
    for (const n of sorted) sum += n;
    const mean = sorted.length === 0 ? 0 : sum / sorted.length;
    let squares = 0;
    for (const n of sorted) squares += (n - mean) * (n - mean);
    scan.walked = { sorted, mean, sd: sorted.length < 2 ? 0 : Math.sqrt(squares / (sorted.length - 1)), ...(scan.repeats === undefined ? {} : { counts: scan.repeats }) };
    scan.numbers = [];
    scan.retained = size;
    this.retained += size;
    // (the sort of the numbers cannot be stopped: it is charged, so the rest of the frame is what is left)
    this.work += sorted.length;
    return true;
  }

  /** The statistics of a rule from what was walked: with the numbers its thresholds are, when it has thresholds (`undefined` when there is nothing to make them from). */
  private statsFrom(p: Prepared, walked: Walked): Stats | undefined {
    const values = thresholdsOf(p.rule);
    if (values === undefined) return walked;
    if (walked.sorted.length === 0) return undefined;
    const stats: Stats = { ...walked };
    // (a number that is not finite, a percent of 1e308 of a span, is no threshold: the rule is not applied, whatever it would have given the colour or the bar)
    stats.thresholds = values.map((v) => {
      const n = this.threshold(p, v, stats);
      return n !== undefined && Number.isFinite(n) ? n : undefined;
    });
    return stats;
  }

  /** The number a threshold is, for the cells of the rule; `undefined` when it is not one (a formula that is not a number). */
  private threshold(p: Prepared, v: CfValue, stats: Stats): number | undefined {
    const sorted = stats.sorted;
    const [min, max] = [sorted[0], sorted[sorted.length - 1]];
    switch (v.type) {
      case 'min':
        return min;
      case 'max':
        return max;
      case 'num':
        return v.value;
      case 'percent':
        // (the range of numbers that overflows, 1e308 over -1e308, is Infinity: the point is then taken between the ends, not past them)
        return Number.isFinite(max - min) ? min + ((max - min) * v.value) / 100 : min * ((100 - v.value) / 100) + max * (v.value / 100);
      case 'percentile':
        return percentile(sorted, v.value / 100);
      default: {
        // (a formula is run once, for the anchor, whatever cell is drawn)
        const compiled = p.formulas.get(v.formula) as Compiled;
        this.work += compiled.cost;
        const result = (this.runner as CfRunner).run(compiled.node, p.anchorRow, p.anchorCol);
        if ((this.runner as CfRunner).overRoom() && !p.slow) {
          p.slow = true;
          p.blocked = true;
          this.slowKeys.add(slowKeyOf(p.rule, { row: p.anchorRow, col: p.anchorCol }));
          this.status.tooExpensive++;
        }
        if (isError(result)) this.status.errors++;
        return isNumber(result) ? result : undefined;
      }
    }
  }
}

/** The thresholds of a rule that draws, in order (a colour scale's stops, a data bar's two ends, an icon set's thresholds); `undefined` for any other rule. */
function thresholdsOf(rule: CfRule): CfValue[] | undefined {
  if (rule.kind === 'colorScale') return rule.stops.map((s) => s.value);
  if (rule.kind === 'dataBar') return [rule.min, rule.max];
  if (rule.kind === 'iconSet') return rule.thresholds;
  return undefined;
}

/** Truth as the engine's IF has it: a number is true unless it is 0, a boolean is itself, anything else (text, a blank, an error) is false; the first value of an array stands for it. */
function truthy(v: unknown): boolean {
  const one = Array.isArray(v) ? (Array.isArray(v[0]) ? v[0][0] : v[0]) : v;
  if (typeof one === 'boolean') return one;
  return typeof one === 'number' && one !== 0 && !Number.isNaN(one);
}

/** A `cellIs` comparison, with the engine's own comparison of values (numbers by value, text without case, a blank as the zero value of the other side). */
function compareWith(operator: string, value: unknown, a: unknown, b: unknown): boolean {
  switch (operator) {
    case 'equal':
      return excelEqual(value, a);
    case 'notEqual':
      return !excelEqual(value, a);
    case 'lessThan':
      return compareValues(value, a) < 0;
    case 'lessThanOrEqual':
      return compareValues(value, a) <= 0;
    case 'greaterThan':
      return compareValues(value, a) > 0;
    case 'greaterThanOrEqual':
      return compareValues(value, a) >= 0;
    case 'between':
      return compareValues(value, a) >= 0 && compareValues(value, b) <= 0;
    default:
      return !(compareValues(value, a) >= 0 && compareValues(value, b) <= 0);
  }
}

/**
 * Passes the value of every stored cell inside `ranges` to `visit` (each cell once, however many ranges hold it), visiting at most `limit` cells: for each range the cells inside it when that is fewer than the stored
 * cells of the sheet, else the stored cells (tested against the range). It can stop and go on: `step` walks until the caller says stop (told how many cells were walked, every `CF_SCAN_CHUNK`: it is called at least once
 * every chunk, so a step always makes some progress), and the next `step` goes on from the next cell. The sheet must not change between steps (the caller makes a new walker when it does).
 */
export class CellWalker {
  private i = 0;
  /** The range at `i` is begun: how it is walked (the cells inside it, or the stored cells tested against it) and where it is. */
  private mode: 'area' | 'stored' | undefined;
  private row = 0;
  private col = 0;
  private stored: Iterator<[number, number, Cell]> | undefined;
  private visited = 0;
  private readonly seen: Set<number> | undefined;
  private readonly storedCells: number;

  constructor(
    private readonly sheet: Sheet,
    private readonly ranges: readonly CfCellRange[],
    private readonly limit: number,
    private readonly visit: (value: unknown) => void
  ) {
    this.storedCells = sheet.cells.size;
    this.seen = ranges.length > 1 ? new Set<number>() : undefined;
  }

  private take(row: number, col: number, cell: Cell | undefined): void {
    if (cell === undefined || cell.value === null || cell.value === undefined) return;
    if (this.seen !== undefined) {
      const key = row * KEY_COLS + col;
      if (this.seen.has(key)) return;
      this.seen.add(key);
    }
    this.visit(cell.value);
  }

  /** Walk on until the ranges are done (`'done'`), the bound was passed (`'over'`) or `charge` said stop (`'more'`). `charge(n)` is told that `n` more cells were walked and says whether to go on. */
  step(charge: (cells: number) => boolean): 'done' | 'over' | 'more' {
    let pending = 0;
    const tick = (): boolean => {
      if (++pending < CF_SCAN_CHUNK) return true;
      const go = charge(pending);
      pending = 0;
      return go;
    };
    while (this.i < this.ranges.length) {
      const r = this.ranges[this.i];
      if (this.mode === undefined) {
        // (a range inside an earlier one, the same one repeated included, holds no cell that one did not: a rule with a thousand copies of the whole sheet is walked once)
        if (this.ranges.length > 1 && covered(this.ranges, this.i)) {
          this.i++;
          continue;
        }
        const area = (r.endRow - r.startRow + 1) * (r.endCol - r.startCol + 1);
        if (area <= this.storedCells) {
          this.visited += area;
          if (this.visited > this.limit) return 'over';
          this.mode = 'area';
          this.row = r.startRow;
          this.col = r.startCol;
        } else {
          this.mode = 'stored';
          this.stored = this.sheet.entries();
        }
      }
      if (this.mode === 'area') {
        while (this.row <= r.endRow) {
          this.take(this.row, this.col, this.sheet.getCell(this.row, this.col));
          if (++this.col > r.endCol) {
            this.col = r.startCol;
            this.row++;
          }
          if (!tick()) return 'more';
        }
      } else {
        for (;;) {
          const next = (this.stored as Iterator<[number, number, Cell]>).next();
          if (next.done === true) break;
          const [row, col, cell] = next.value;
          if (++this.visited > this.limit) return 'over';
          if (row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol) this.take(row, col, cell);
          if (!tick()) return 'more';
        }
      }
      this.mode = undefined;
      this.stored = undefined;
      this.i++;
    }
    if (pending > 0) charge(pending);
    return 'done';
  }
}

/** Pass the value of every stored cell inside `ranges` to `visit` in one go (a `CellWalker` run to its end); false when the bound `limit` was passed. */
export function scanCells(sheet: Sheet, ranges: readonly CfCellRange[], limit: number, visit: (value: unknown) => void): boolean {
  return new CellWalker(sheet, ranges, limit, visit).step(() => true) === 'done';
}

/** Whether the range at `at` is inside one of the ranges before it. */
function covered(ranges: readonly CfCellRange[], at: number): boolean {
  const r = ranges[at];
  for (let i = 0; i < at; i++) {
    const o = ranges[i];
    if (r.startRow >= o.startRow && r.endRow <= o.endRow && r.startCol >= o.startCol && r.endCol <= o.endCol) return true;
  }
  return false;
}

/** A painter for a sheet of a workbook (`workbook.getCfPainter` makes one). */
export function createCfPainter(host: CfHost, options: CfPainterOptions = {}): CfPainter {
  return new Painter(host, options);
}
