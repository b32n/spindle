// A stable-id formula tree from anything a peer, a saved document or a file's rule holds (S17: the formulas of conditional formats are kept as trees, in the shared document as JSON). The tree is REBUILT, node by node and
// field by field, from what is known to be valid: the type of a node and its operator are from lists, the function it calls must be in the catalog the engine has, every id is a bounded string, every number is
// finite, every count and string is bounded, and the depth and the number of nodes are bounded (so a cycle, or a tree a peer made huge, is refused, and nothing recurses further than `MAX_STABLE_AST_DEPTH`). Nothing is
// spread: a key that is not one of the node's own (`__proto__`, `constructor`, `toString`...) is never read and never copied, and a field that does not belong to the node's type is dropped. A tree with anything wrong is
// `undefined` as a whole, never a part of it: a formula with a node missing means something else.

import { isLineId } from '../line-format';
import { getRegisteredFunctionNames } from './functions';
import type { StableCellRef, StableFormulaNode, StableRangeRef } from './stable-ast';
import type { FormulaNodeType } from './types';

/** The most nodes a formula of a conditional format may have (an element of an array constant is a node), and the deepest it may nest. */
export const MAX_STABLE_AST_NODES = 256;
export const MAX_STABLE_AST_DEPTH = 32;
/** The longest string, name, sheet name or function name in a tree. */
const MAX_STRING = 255;
const MAX_FUNCTION_NAME = 64;
const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;

const TYPES: ReadonlySet<string> = new Set<FormulaNodeType>(['number', 'string', 'cell', 'range', 'function', 'operator', 'variable', 'error', 'array', 'percent', 'implicit', 'spillref', 'ref3d']);
/** The operators of the syntax: comparisons, text, arithmetic and the reference operators (range, intersection, union). */
const OPERATORS: ReadonlySet<string> = new Set(['=', '<>', '<', '>', '<=', '>=', '&', '+', '-', '*', '/', '^', ' ', ':', ',']);

let known: ReadonlySet<string> | undefined;

const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
/** The value of an own property (an inherited one is none: a peer's object can have any prototype). */
const get = (o: Record<string, unknown>, key: string): unknown => (Object.prototype.hasOwnProperty.call(o, key) ? o[key] : undefined);
/** A copy of a string that does not hold on to the text it was cut from. */
const own = (s: string): string => `\0${s}`.slice(1);
const text = (v: unknown, max: number = MAX_STRING): v is string => typeof v === 'string' && v.length > 0 && v.length <= max;
const whole = (v: unknown, lo: number, hi: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= lo && v <= hi;

function sanitizeRef(value: unknown): StableCellRef | undefined {
  if (!isObject(value)) return undefined;
  const rowId = get(value, 'rowId');
  const colId = get(value, 'colId');
  const rowAbsolute = get(value, 'rowAbsolute');
  const colAbsolute = get(value, 'colAbsolute');
  if (!isLineId(rowId) || !isLineId(colId) || typeof rowAbsolute !== 'boolean' || typeof colAbsolute !== 'boolean') return undefined;
  const out: StableCellRef = { rowId: own(rowId), colId: own(colId), rowAbsolute, colAbsolute };
  const sheetName = get(value, 'sheetName');
  if (sheetName !== undefined) {
    if (!text(sheetName)) return undefined;
    out.sheetName = own(sheetName);
  }
  // (the position a reference to a sheet that did not exist is kept at: both or neither)
  const row = get(value, 'unresolvedRow');
  const col = get(value, 'unresolvedCol');
  if (row !== undefined || col !== undefined) {
    if (!whole(row, -(MAX_ROW + 1), MAX_ROW) || !whole(col, -(MAX_COL + 1), MAX_COL)) return undefined;
    out.unresolvedRow = row;
    out.unresolvedCol = col;
  }
  return out;
}

function sanitizeRange(value: unknown): StableRangeRef | undefined {
  if (!isObject(value)) return undefined;
  const start = sanitizeRef(get(value, 'start'));
  const end = sanitizeRef(get(value, 'end'));
  if (start === undefined || end === undefined) return undefined;
  const axis = get(value, 'whole');
  if (axis !== undefined && axis !== 'column' && axis !== 'row') return undefined;
  return { start, end, ...(axis === undefined ? {} : { whole: axis }) };
}

/** An element of an array constant: a finite number, a bounded string, a boolean or a tagged error. */
function sanitizeElement(value: unknown): unknown {
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined;
  if (typeof value === 'string') return value.length <= MAX_STRING ? own(value) : undefined;
  if (typeof value === 'boolean') return value;
  if (isObject(value)) {
    const error = get(value, 'error');
    return typeof error === 'string' && error.length > 0 && error.length <= MAX_FUNCTION_NAME ? { error: own(error) } : undefined;
  }
  return undefined;
}

interface Budget {
  nodes: number;
}

function build(value: unknown, depth: number, budget: Budget): StableFormulaNode | undefined {
  if (depth > MAX_STABLE_AST_DEPTH || --budget.nodes < 0 || !isObject(value)) return undefined;
  const type = get(value, 'type');
  if (typeof type !== 'string' || !TYPES.has(type)) return undefined;
  const out: StableFormulaNode = { type: type as FormulaNodeType };
  const child = (key: 'left' | 'right'): StableFormulaNode | undefined => build(get(value, key), depth + 1, budget);
  switch (out.type) {
    case 'number': {
      // (an empty argument is a number node with no value)
      const v = get(value, 'value');
      if (v !== undefined) {
        if (typeof v !== 'number' || !Number.isFinite(v)) return undefined;
        out.value = v;
      }
      return out;
    }
    case 'string':
    case 'error': {
      const v = get(value, 'value');
      if (typeof v !== 'string' || v.length > MAX_STRING) return undefined;
      out.value = own(v);
      return out;
    }
    case 'cell':
    case 'spillref': {
      const ref = sanitizeRef(get(value, 'cellRef'));
      if (ref === undefined) return undefined;
      out.cellRef = ref;
      return out;
    }
    case 'range': {
      const range = sanitizeRange(get(value, 'rangeRef'));
      if (range === undefined) return undefined;
      out.rangeRef = range;
      return out;
    }
    case 'ref3d': {
      // (one reference or one range, on the first sheet, and the last sheet of the span)
      const cell = get(value, 'cellRef');
      const range = get(value, 'rangeRef');
      const sheetEnd = get(value, 'sheetEnd');
      if ((cell === undefined) === (range === undefined) || !text(sheetEnd)) return undefined;
      if (cell !== undefined) {
        const ref = sanitizeRef(cell);
        if (ref === undefined || ref.sheetName === undefined) return undefined;
        out.cellRef = ref;
      } else {
        const r = sanitizeRange(range);
        if (r === undefined || r.start.sheetName === undefined) return undefined;
        out.rangeRef = r;
      }
      out.sheetEnd = own(sheetEnd);
      return out;
    }
    case 'variable': {
      const v = get(value, 'value');
      if (!text(v)) return undefined;
      out.value = own(v);
      const scope = get(value, 'scope');
      if (scope !== undefined) {
        if (!text(scope)) return undefined;
        out.scope = own(scope);
      }
      return out;
    }
    case 'function': {
      const name = get(value, 'functionName');
      known ??= getRegisteredFunctionNames();
      const args = get(value, 'args');
      if (!text(name, MAX_FUNCTION_NAME) || !known.has(name) || !Array.isArray(args) || args.length > budget.nodes) return undefined;
      out.functionName = own(name);
      out.args = [];
      for (const arg of args) {
        const node = build(arg, depth + 1, budget);
        if (node === undefined) return undefined;
        out.args.push(node);
      }
      return out;
    }
    case 'operator': {
      const operator = get(value, 'operator');
      if (typeof operator !== 'string' || !OPERATORS.has(operator)) return undefined;
      out.operator = operator;
      const left = child('left');
      const right = child('right');
      if (left === undefined || right === undefined) return undefined;
      out.left = left;
      out.right = right;
      return out;
    }
    case 'percent':
    case 'implicit': {
      const left = child('left');
      if (left === undefined) return undefined;
      out.left = left;
      return out;
    }
    default: {
      // array: a rectangle of constants (each element counts as a node)
      const rows = get(value, 'value');
      if (!Array.isArray(rows) || rows.length === 0 || rows.length > budget.nodes) return undefined;
      const matrix: unknown[][] = [];
      let width = -1;
      for (const row of rows) {
        if (!Array.isArray(row) || row.length === 0 || (width >= 0 && row.length !== width) || (budget.nodes -= row.length) < 0) return undefined;
        width = row.length;
        const clean: unknown[] = [];
        for (const element of row) {
          const e = sanitizeElement(element);
          if (e === undefined) return undefined;
          clean.push(e);
        }
        matrix.push(clean);
      }
      out.value = matrix;
      return out;
    }
  }
}

/**
 * The tree a value stands for, rebuilt (nothing of `value` is shared with the result), or `undefined` when it is not a valid one or is over the bounds (`nodes`, `depth`: at most `MAX_STABLE_AST_NODES`
 * nodes and `MAX_STABLE_AST_DEPTH` levels; a lower bound can be asked for, never a higher).
 */
export function sanitizeStableAst(value: unknown, nodes: number = MAX_STABLE_AST_NODES): StableFormulaNode | undefined {
  return build(value, 1, { nodes: Math.min(nodes, MAX_STABLE_AST_NODES) });
}
