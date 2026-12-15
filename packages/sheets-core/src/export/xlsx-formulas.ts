// What the XLSX adapter needs to know about a formula: whether the engine can evaluate it, and an array formula's extent.
// The file's text goes in as the editor form (future-function prefixes already removed, see `fromFileFormula` in the io package).

import { FormulaParser, MAX_FORMULA_LENGTH } from '../formula-parser/parser';
import type { ParsedFormulaNode } from '../formula-parser/types';
import { getRegisteredFunctionNames } from '../formula-parser/functions';
import { columnIndexToLabel, columnLabelToIndex } from '../formula-parser/cell-reference';
import { tokenize, type Token } from '../formula-parser/tokenizer';
import { editAt, rangeOperands } from './implicit-intersection';
import { hasRelativeReference, parseDefinition } from '../defined-names';
import { foldDefinedName, type DefinedNameSupport } from '@b32nio/spindle-shared';

let parser: FormulaParser | undefined;
/** The one parser of this module (made when first needed). */
function engine(): FormulaParser {
  return (parser ??= new FormulaParser());
}
let known: ReadonlySet<string> | undefined;

/**
 * True when the engine can evaluate the formula: it parses, every function it calls is implemented and every defined name it uses is in
 * `usableNames` (the upper-cased names the file defines that the editor keeps and can calculate; none without it). Anything else is kept as
 * the file's saved result (`cachedOnly`) rather than shown as `#NAME?`.
 */
export function isFormulaEvaluable(formula: string, usableNames?: ReadonlySet<string>): boolean {
  const used = usedNames(formula);
  return used !== undefined && used.every((name) => usableNames?.has(name) === true);
}

/** The defined names the engine's reading of `formula` uses (upper-cased, first-seen order, no repeats), or undefined when it cannot evaluate the formula anyway (a syntax or a function it lacks). */
function usedNames(formula: string): string[] | undefined {
  parser ??= new FormulaParser();
  known ??= getRegisteredFunctionNames();
  const parsed = parser.parse(formula);
  if (parsed.error) return undefined;
  const names = new Set<string>();
  // iterative: a formula nested thousands deep must not need that much stack
  const stack: ParsedFormulaNode[] = [parsed.ast];
  while (stack.length > 0) {
    const node = stack.pop() as ParsedFormulaNode;
    if (node.type === 'variable') names.add(foldDefinedName(String(node.value)));
    if (node.type === 'function' && !known.has(node.functionName as string)) return undefined;
    if (node.args) for (const arg of node.args) stack.push(arg);
    if (node.left) stack.push(node.left);
    if (node.right) stack.push(node.right);
  }
  return Array.from(names);
}

/** The most names one definition may use for the editor to calculate it (more is kept as text: the check of a chain of names stays small). */
const MAX_USED_NAMES = 64;

/**
 * What the editor does with the definition of a defined name of a file (text without `=`): `false` when it cannot calculate it (it does
 * not read, calls a function the engine lacks, uses a structured or external reference, or uses too many names), `'relative'` when it has a
 * relative reference (Excel reads it relative to the active cell: the name is kept as text, never made absolute), `true` when it can
 * calculate it and the definition uses no name, else the names it uses (a formula using this name is calculated only when those can be).
 * `builtin`: the print area or titles, whose relative references are read as absolute.
 * A list of references with commas (how print titles are written) is read as a union.
 */
export function definedNameSupport(ref: string, builtin = false): DefinedNameSupport {
  const ast = parseDefinition(engine(), ref);
  // (the print area and titles are read as absolute whatever the file wrote: no cell they are relative to)
  if (!builtin && ast !== undefined && hasRelativeReference(ast)) return 'relative';
  const used = usedNames(ref) ?? usedNames(`(${ref})`);
  if (used === undefined || used.length > MAX_USED_NAMES) return false;
  return used.length === 0 ? true : used;
}

/** Functions whose result is one value however many cells their arguments are: a name defined by one is not a range (`SUM(Sales)`). */
const SCALAR_RESULT_FUNCTIONS: ReadonlySet<string> = new Set(['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'COUNTBLANK', 'MIN', 'MAX', 'PRODUCT', 'MEDIAN', 'SUMPRODUCT', 'ROWS', 'COLUMNS']);

/** The definition's value can be more than one cell: anything but literals, single cells and arithmetic over them (a range, a 3D reference, an array constant, a call but one of the aggregates in `SCALAR_RESULT_FUNCTIONS`: it may return a range). */
function mayBeMultiCell(node: ParsedFormulaNode, deps: Set<string>): boolean {
  const stack: ParsedFormulaNode[] = [node];
  while (stack.length > 0) {
    const n = stack.pop() as ParsedFormulaNode;
    switch (n.type) {
      case 'number':
      case 'string':
      case 'error':
      case 'cell':
        break;
      case 'variable':
        deps.add(foldDefinedName(String(n.value)));
        break;
      case 'function':
        if (!SCALAR_RESULT_FUNCTIONS.has(String(n.functionName).toUpperCase())) return true;
        break;
      case 'percent':
      case 'implicit':
        stack.push(n.left as ParsedFormulaNode);
        break;
      case 'operator':
        if (n.operator === ':' || n.operator === ' ' || n.operator === ',') return true;
        if (n.left) stack.push(n.left);
        if (n.right) stack.push(n.right);
        break;
      default:
        return true;
    }
  }
  return false;
}

/**
 * The names (upper-cased, whatever their scope) that can stand for more than one cell, so a legacy formula (no array mark) that uses one as an
 * operand intersects it with its own row or column, as Excel does with a range: a definition that is a range, a whole column or row, a 3D
 * reference, an array constant or a call (not a SUM and the like), and any name that uses one of those through any depth (a definition the engine cannot read is not
 * looked at: a formula using it is kept as saved). Scope is ignored on purpose: a name is "multi" when any of its definitions (the workbook's or a sheet's) is, which is harmless
 * because an `@` before a single-cell name does nothing and the export takes it off again. Linear in the size of the input.
 */
export function multiCellDefinedNames(defs: ReadonlyArray<{ name: string; refersTo: string }>): Set<string> {
  const multi = new Set<string>();
  const users = new Map<string, string[]>();
  const queue: string[] = [];
  for (const { name, refersTo } of defs) {
    const key = foldDefinedName(name);
    const ast = parseDefinition(engine(), refersTo);
    const deps = new Set<string>();
    if (ast !== undefined && mayBeMultiCell(ast, deps)) {
      if (!multi.has(key)) {
        multi.add(key);
        queue.push(key);
      }
    }
    for (const dep of deps) {
      const list = users.get(dep);
      if (list) list.push(key);
      else users.set(dep, [key]);
    }
  }
  // a name that uses a name that can be a range can be one
  while (queue.length > 0) {
    for (const user of users.get(queue.pop() as string) ?? []) {
      if (multi.has(user)) continue;
      multi.add(user);
      queue.push(user);
    }
  }
  return multi;
}

const RANGE = /^\$?([A-Z]{1,3})\$?([0-9]{1,7})(?::\$?([A-Z]{1,3})\$?([0-9]{1,7}))?$/i;

/** First cell (0-based) and size of an A1 range or cell (`G11:G15` starts at row 10, column 6 and is 5 x 1); undefined when it is not one. */
export function parseRange(ref: string): { row: number; col: number; rows: number; cols: number } | undefined {
  const m = RANGE.exec(ref);
  if (!m) return undefined;
  const r1 = Number(m[2]);
  const c1 = columnLabelToIndex(m[1].toUpperCase());
  const r2 = m[4] === undefined ? r1 : Number(m[4]);
  const c2 = m[3] === undefined ? c1 : columnLabelToIndex(m[3].toUpperCase());
  if (r1 < 1 || r2 < r1 || c2 < c1) return undefined;
  return { row: r1 - 1, col: c1, rows: r2 - r1 + 1, cols: c2 - c1 + 1 };
}

/** Rows and columns of an A1 range or cell (`G11:G15` is 5 x 1); undefined when it is not one. */
export function rangeSpan(ref: string): { rows: number; cols: number } | undefined {
  const range = parseRange(ref);
  return range && { rows: range.rows, cols: range.cols };
}

/** The A1 range of `rows` x `cols` cells whose first cell is at (`row`, `col`), both 0-based (a single cell for 1 x 1). */
export function spanRef(row: number, col: number, rows: number, cols: number): string {
  const first = `${columnIndexToLabel(col)}${row + 1}`;
  return rows === 1 && cols === 1 ? first : `${first}:${columnIndexToLabel(col + cols - 1)}${row + rows}`;
}

/**
 * A formula a file saved without the array or dynamic-array mark is a legacy one: where Excel works out a range of several cells for one value
 * (an operand of its own operators, `=A1:A3*2`, `=A1:A3`; an argument of a function that takes a value, `=LEN(A1:A3)`; an operand inside such an
 * argument, `=IF(A1:A3>1,1,0)`, or inside the arithmetic of a function that reads references, `=SUM(A1:A3*2)`), it takes the one cell of the range in the
 * formula's row (or column), or `#VALUE!` when there is none. Excel 365 shows that with `@` (`=@A1:A3*2`), and so does this: the `@` is put before each such range.
 * The export takes it out again (`withoutImplicitIntersection`), so the file keeps the text it had. The rule is `rangeOperands` in
 * `implicit-intersection.ts` and the class of each parameter in `formula-parser/functions/arg-classes.ts`.
 *
 * A range that a function takes whole stays bare (`SUM(A1:A3)`, `VLOOKUP(x,A1:B3,2,0)`), and so does everything inside an array parameter
 * (`SUMPRODUCT(A1:A3*2)`); a formula with a union (a comma in a group), an intersection (space), a spill reference or anything the tokenizer rejects is left as it is.
 * This is applied to what a file's legacy formulas say, once, on import: a formula typed in the editor keeps array semantics (no `@` is added to it).
 *
 * A defined name that can be more than one cell (`multi`, see `multiCellDefinedNames`) is an operand like a range: `=Col*2` with `Col`
 * = `Data!$B$2:$B$6` is `=@Col*2`, the one cell of the name in the formula's row, as Excel has it, and `=ROUND(Col,0)` is `=ROUND(@Col,0)`. (A name that is one cell or a constant is left as it is.)
 */
export function withImplicitIntersection(formula: string, multi?: ReadonlySet<string>, onLimit?: () => void): string {
  const found = rangeOperands(formula, multi);
  if (found === undefined || found.some((r) => r.explicit)) return formula;
  const positions = found.filter((r) => r.intersect).map((r) => r.pos);
  // the cell's formula (this text after the `=`) with its `@` must still fit the parser's limit, or the cell would stop being evaluable and export as `_xlfn.SINGLE`: it stays as the file had it,
  // and `onLimit` says so (the import keeps such a cell as saved: left to the engine it would be calculated with array semantics, where Excel intersects)
  if (formula.length + positions.length < MAX_FORMULA_LENGTH) return editAt(formula, positions, false);
  if (positions.length > 0) onLimit?.();
  return formula;
}

function countAt(formula: string): number {
  let n = 0;
  for (let i = formula.indexOf('@'); i >= 0; i = formula.indexOf('@', i + 1)) n++;
  return n;
}

/**
 * The export of a formula that goes out without the array or dynamic-array mark: an `@` directly before a range operand that the legacy rule
 * intersects (the places `withImplicitIntersection` puts it, or a user typed it) is dropped, because Excel applies the same intersection to that
 * range in a formula without the mark, and `_xlfn.SINGLE(A1:A3)` is a function Excel 2016 and earlier do not know (`#NAME?`). The same holds for a
 * defined name that can be a range (`multi`). An `@` before anything else (a call, any other name, a spill reference) and one where the rule would not
 * intersect (`SUM(@A1:A3)`, inside an array parameter) stays: there it is not the same as no `@`.
 */
export function withoutImplicitIntersection(formula: string, multi?: ReadonlySet<string>): string {
  const at = countAt(formula);
  if (at === 0) return formula;
  // the limit is on the text without the `@` that goes: an import's `@` never makes a formula too long to be taken off (a typed `@` over the limit stays, as `_xlfn.SINGLE`; an import adds at most one `@` per four characters, so a text with more than half the limit in `@` is never read)
  const found = rangeOperands(formula, multi, MAX_FORMULA_LENGTH + Math.min(at, MAX_FORMULA_LENGTH / 2));
  if (found === undefined) return formula;
  const positions = found.filter((r) => r.explicit && r.intersect).map((r) => r.pos);
  return formula.length - positions.length > MAX_FORMULA_LENGTH ? formula : editAt(formula, positions, true);
}

/**
 * Whether the formula uses a name in `multi` anywhere (an operand, or inside a call: `ROUND(Col,0)`, where the engine and Excel can differ on what
 * a range stands for). `Total(` is a call, not a name; a formula the tokenizer rejects uses none (it is kept as saved elsewhere).
 */
export function usesMultiCellName(formula: string, multi: ReadonlySet<string>): boolean {
  if (multi.size === 0) return false;
  let tokens: Token[];
  try {
    tokens = tokenize(formula);
  } catch {
    return false;
  }
  return tokens.some((t, i) => t.kind === 'ident' && multi.has(foldDefinedName(t.text)) && !(tokens[i + 1]?.kind === 'op' && (tokens[i + 1] as { text: string }).text === '('));
}

/** What the model makes of a file's formula (`modelFormula`). */
export interface ModelFormula {
  /** The text the cell holds, with its `=`. */
  formula: string;
  /** The engine cannot evaluate it (or its `@` would pass the parser's limit): the text is the file's own and the cell keeps the result the file saved. */
  cachedOnly: boolean;
  /** The text with its `@` would pass the parser's limit (`cachedOnly` as well). */
  limited: boolean;
  /** A legacy formula that uses a name that can be a range, with a saved result: the engine's result is held to it once evaluated. */
  named: boolean;
}

/**
 * The formula of a cell as the model keeps it: the editor's form of the text (no `_xlfn.` and friends) when the engine can evaluate it, else the file's text as it is. A formula without the array mark is a
 * legacy one: a multi-cell range it uses as an operand is intersected, as Excel does. One function for the open of a sheet's cells and for the build that holds them back, so the two cannot differ.
 */
export function modelFormula(raw: string, array: boolean, value: unknown, fromFile: (formula: string) => string, usable: ReadonlySet<string>, multi: ReadonlySet<string>): ModelFormula {
  const text = fromFile(raw);
  if (!isFormulaEvaluable(text, usable)) return { formula: `=${raw}`, cachedOnly: true, limited: false, named: false };
  let overLimit = false;
  const formula = `=${array ? text : withImplicitIntersection(text, multi, () => (overLimit = true))}`;
  // (with its `@` the text would pass the parser's limit: the formula is kept as saved, like one over the limit as it is)
  if (overLimit) return { formula: `=${raw}`, cachedOnly: true, limited: true, named: false };
  // (a legacy formula that uses a name that can be a range, in a call too: `ROUND(Col,0)`, is held to the result the file saved once the engine has evaluated it)
  return { formula, cachedOnly: false, limited: false, named: !array && value != null && usesMultiCellName(text, multi) };
}
