// What the XLSX adapter needs to know about a formula: whether the engine can evaluate it, and an array formula's extent.
// The file's text goes in as the editor form (future-function prefixes already removed, see `fromFileFormula` in the io package).

import { FormulaParser } from '../formula-parser/parser';
import type { ParsedFormulaNode } from '../formula-parser/types';
import { getRegisteredFunctionNames } from '../formula-parser/functions';
import { columnIndexToLabel, columnLabelToIndex } from '../formula-parser/cell-reference';
import { tokenize, type Token } from '../formula-parser/tokenizer';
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
 * A formula a file saved without the array or dynamic-array mark is a legacy one: where it uses a range of several cells as an
 * operand of its own operators (`=A1:A3*2`, `=A1:A3`), Excel takes the one cell of the range in the formula's row (or column), or
 * `#VALUE!` when there is none. Excel 365 shows that with `@` (`=@A1:A3*2`), and so does this: the `@` is put before each such range.
 * The export takes it out again (`withoutImplicitIntersection`), so the file keeps the text it had.
 *
 * Only a range outside every parenthesis and call is changed. What a function does with a range argument depends on the function
 * (SUM takes the whole range, ROUND the cell in its row), so a call's arguments, a group and an array constant are left as they are,
 * and so is a formula with a union, an intersection (space), a spill reference or anything the tokenizer rejects.
 *
 * A defined name that can be more than one cell (`multi`, see `multiCellDefinedNames`) is an operand like a range: `=Col*2` with `Col`
 * = `Data!$B$2:$B$6` is `=@Col*2`, the one cell of the name in the formula's row, as Excel has it. (A name that is one cell or a constant is left as it is.)
 */
export function withImplicitIntersection(formula: string, multi?: ReadonlySet<string>): string {
  const found = rangeOperands(formula, multi);
  if (found === undefined || found.some((r) => r.explicit)) return formula;
  let out = formula;
  for (const { pos } of found.reverse()) out = `${out.slice(0, pos)}@${out.slice(pos)}`;
  return out;
}

/**
 * The export of a formula that goes out without the array or dynamic-array mark: an `@` directly before a range operand (the places
 * `withImplicitIntersection` puts it, or a user typed it) is dropped, because Excel applies the same intersection to that range in a
 * formula without the mark, and `_xlfn.SINGLE(A1:A3)` is a function Excel 2016 and earlier do not know (`#NAME?`). The same holds for a
 * defined name that can be a range (`multi`). An `@` before anything else (a call, any other name, a spill reference) and one inside a call
 * or group stays: there it is not the same as no `@`.
 */
export function withoutImplicitIntersection(formula: string, multi?: ReadonlySet<string>): string {
  if (!formula.includes('@')) return formula;
  const found = rangeOperands(formula, multi);
  if (found === undefined) return formula;
  let out = formula;
  for (const { pos, explicit } of found.reverse()) if (explicit) out = `${out.slice(0, pos - 1)}${out.slice(pos)}`;
  return out;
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

/**
 * The multi-cell range operands (and the names in `multi`) outside every parenthesis and call, as the position of the range (with its sheet prefix) and whether an
 * `@` sits directly before it (so the `@` is at `pos - 1`); undefined when the formula has nothing to talk about: it has no colon,
 * the tokenizer rejects it, or it has a union, an intersection, a spill reference or a range of ranges.
 */
function rangeOperands(formula: string, multi?: ReadonlySet<string>): Array<{ pos: number; explicit: boolean }> | undefined {
  // every range has a colon: most formulas need no tokenizing
  if (!formula.includes(':') && !(multi && multi.size > 0)) return undefined;
  let tokens: Token[];
  try {
    tokens = tokenize(formula);
  } catch {
    return undefined;
  }
  const found: Array<{ pos: number; explicit: boolean }> = [];
  let depth = 0;
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.kind === 'op') {
      if (t.text === '(' || t.text === '{') depth++;
      else if (t.text === ')' || t.text === '}') depth--;
      else if (t.text === '#' || (t.text === ',' && depth === 0)) return undefined;
      continue;
    }
    if (i > 0 && t.space && tokens[i - 1].kind !== 'op') return undefined;
    if (depth !== 0) continue;
    // an optional sheet prefix, then a range of more than one cell: A1:B2 is `cell : cell`, A:A and 1:1 are one token
    const start = t.kind === 'sheet' ? i + 1 : i;
    if (t.kind === 'sheet' && t.end !== undefined) {
      i++; // a 3D reference is one operand: the cell after its prefix is not a range of its own
      continue;
    }
    const first = tokens[start];
    let length = 0;
    if (first?.kind === 'colrange' || first?.kind === 'rowrange') length = 1;
    // a defined name that can be a range (`Total`, or `Sheet1!Total`; `Total(` is a call)
    else if (first?.kind === 'ident' && multi?.has(foldDefinedName(first.text)) && !(tokens[start + 1]?.kind === 'op' && (tokens[start + 1] as { text: string }).text === '(')) length = 1;
    else if (first?.kind === 'cell') {
      const colon = tokens[start + 1];
      const last = tokens[start + 2];
      if (colon?.kind === 'op' && colon.text === ':' && last?.kind === 'cell') {
        if (last.row !== first.row || last.col !== first.col) length = 3;
      }
    }
    if (length === 0) continue;
    const before = tokens[i - 1];
    const after = tokens[start + length];
    if ((before?.kind === 'op' && before.text === ':') || (after?.kind === 'op' && after.text === ':')) return undefined;
    found.push({ pos: t.pos, explicit: before?.kind === 'op' && before.text === '@' });
    i = start + length - 1;
  }
  return found;
}
