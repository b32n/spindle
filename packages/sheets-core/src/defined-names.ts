// Defined names (named ranges, constants and formulas), print areas and print titles.
//
// A name has a scope (the workbook, or one sheet by its id), a name, and the formula text it refers to (`Sheet1!$A$1:$B$3`, `0.05`,
// `Sheet1!$A$1*2`, `OtherName`). Names are unique in a scope without regard to case (the fold sheet names use). The model keeps each
// definition as a stable-id AST like a cell formula, so it follows inserted rows, a renamed sheet and a deleted one; the text is what the
// file and the shared document carry (it is rendered from the AST, and parsed again by every peer that loads it).
//
// Everything that comes from outside (a file, a peer, saved JSON) is checked by `sanitizeNameData` before it is used, and lookups go through
// a Map, never an object keyed by a name.

import {
  DEFINED_NAME_MAX_REFERS_TO,
  MAX_DEFINED_NAMES,
  canonicalDefinedName,
  describeDefinedNameProblem,
  definedNameProblem,
  foldDefinedName,
  isKeptBuiltinName,
  isStorableDefinedName,
} from '@b32nio/spindle-shared';
import type { FormulaParser } from './formula-parser/parser';
import type { CellReference, ParsedFormulaNode } from './formula-parser/types';
import { StableRefDeletedError, toStableAst, type SheetResolver, type StableFormulaNode } from './formula-parser/stable-ast';
import type { Sheet } from './types';

/** A defined name as the model stores, saves and shares it. */
export interface DefinedNameData {
  /** The name as typed (a built-in is `_xlnm.Print_Area` or `_xlnm.Print_Titles`). */
  name: string;
  /** The id of the sheet the name is local to; absent: workbook scope. A built-in is always local. */
  scope?: string;
  /** What the name refers to: a formula without the leading `=`, sheet names as the workbook shows them. */
  refersTo: string;
  /** Not listed by default in Excel's Name Manager; kept as the file said. */
  hidden?: boolean;
  /** A note the file carried (at most 255 characters). */
  comment?: string;
}

/** What the model returns for a name: the saved data and whether the editor can evaluate it. */
export interface DefinedName extends DefinedNameData {
  /** False for a name whose definition the formula engine cannot read (kept as text, written back, but a formula using it keeps its saved value). */
  evaluable: boolean;
}

export type DefinedNameErrorCode = 'invalid' | 'duplicate' | 'refersTo' | 'notFound' | 'limit' | 'scope';

/** Why a name could not be added or changed (the message is meant for a dialog). */
export class DefinedNameError extends Error {
  readonly code: DefinedNameErrorCode;
  constructor(code: DefinedNameErrorCode, message: string) {
    super(message);
    this.name = 'DefinedNameError';
    this.code = code;
  }
}

/** The longest comment kept (Excel's limit). */
export const MAX_NAME_COMMENT = 255;
/** The longest sheet id a name may be scoped to (ids are short: a longer one is not one). */
const MAX_SCOPE_LENGTH = 128;

/** The key of a name in its scope: `w:NAME` for the workbook, `s:<sheetId>:NAME` for a sheet. The Y map of a shared workbook uses the same keys. */
export function nameKey(name: string, scope?: string): string {
  return scope === undefined ? `w:${foldDefinedName(name)}` : `s:${scope}:${foldDefinedName(name)}`;
}

function own(value: object, key: string): unknown {
  return Object.prototype.hasOwnProperty.call(value, key) ? (value as Record<string, unknown>)[key] : undefined;
}

/**
 * A name from outside (a peer's Y value, a saved document, a file's reader result) as data the model can hold, or undefined when it cannot
 * be one: not an object, a name that is not valid, a built-in that is not local to a sheet, a definition that is not text or is empty or too
 * long. Only the five known fields are read, and only as their own properties.
 */
export function sanitizeNameData(value: unknown): DefinedNameData | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const name = own(value, 'name');
  if (!isStorableDefinedName(name)) return undefined;
  const rawScope = own(value, 'scope');
  let scope: string | undefined;
  if (rawScope !== undefined) {
    if (typeof rawScope !== 'string' || rawScope.length === 0 || rawScope.length > MAX_SCOPE_LENGTH) return undefined;
    scope = rawScope;
  }
  if (isKeptBuiltinName(name) && scope === undefined) return undefined;
  const rawRefers = own(value, 'refersTo');
  if (typeof rawRefers !== 'string') return undefined;
  const refersTo = rawRefers.trim().replace(/^=\s*/, '');
  if (refersTo.length === 0 || refersTo.length > DEFINED_NAME_MAX_REFERS_TO) return undefined;
  const out: DefinedNameData = { name: canonicalDefinedName(name), refersTo };
  if (scope !== undefined) out.scope = scope;
  if (own(value, 'hidden') === true) out.hidden = true;
  const comment = own(value, 'comment');
  if (typeof comment === 'string' && comment.length > 0) out.comment = comment.slice(0, MAX_NAME_COMMENT);
  return out;
}

/** A name in the table: the data, and the definition read as a stable-id AST (undefined when the engine cannot read the text: it is kept as text). */
export interface NameEntry extends DefinedNameData {
  ast?: StableFormulaNode;
}

/** The names of a workbook by key. A Map throughout: a name is untrusted text. */
export class DefinedNameTable {
  private readonly entries = new Map<string, NameEntry>();

  get size(): number {
    return this.entries.size;
  }

  get(name: string, scope?: string): NameEntry | undefined {
    return this.entries.get(nameKey(name, scope));
  }

  has(name: string, scope?: string): boolean {
    return this.entries.has(nameKey(name, scope));
  }

  set(entry: NameEntry): void {
    this.entries.set(nameKey(entry.name, entry.scope), entry);
  }

  delete(name: string, scope?: string): boolean {
    return this.entries.delete(nameKey(name, scope));
  }

  clear(): void {
    this.entries.clear();
  }

  /** Makes this table hold what `other` holds (the entries themselves, in their order). */
  replaceWith(other: DefinedNameTable): void {
    this.entries.clear();
    for (const [key, entry] of other.entries) this.entries.set(key, entry);
  }

  /** The name a formula on `sheetId` means by `name`: the sheet's own name wins over the workbook's. */
  resolve(name: string, sheetId: string | undefined): NameEntry | undefined {
    return (sheetId === undefined ? undefined : this.get(name, sheetId)) ?? this.get(name);
  }

  /** Every entry: the workbook's names by name, then each sheet's (in the order of `sheetOrder`) by name. A scope not in `sheetOrder` has no names listed. */
  sorted(sheetOrder: readonly string[]): NameEntry[] {
    const byName = (a: NameEntry, b: NameEntry): number => {
      const [x, y] = [foldDefinedName(a.name), foldDefinedName(b.name)];
      return x < y ? -1 : 1; // (two names of one scope never fold alike)
    };
    const workbook: NameEntry[] = [];
    const local = new Map<string, NameEntry[]>();
    for (const entry of this.entries.values()) {
      if (entry.scope === undefined) workbook.push(entry);
      else {
        const list = local.get(entry.scope);
        if (list) list.push(entry);
        else local.set(entry.scope, [entry]);
      }
    }
    const out = workbook.sort(byName);
    for (const id of sheetOrder) out.push(...(local.get(id) ?? []).sort(byName));
    return out;
  }

  values(): IterableIterator<NameEntry> {
    return this.entries.values();
  }
}

/** Validates a name for adding or renaming (throws a `DefinedNameError` with a sentence for the dialog). */
export function assertValidName(name: string): void {
  const problem = definedNameProblem(name);
  if (problem !== undefined) throw new DefinedNameError('invalid', describeDefinedNameProblem(problem));
}

/** Clamps the table to `MAX_DEFINED_NAMES`: whether one more name fits. */
export function hasRoomForName(table: DefinedNameTable): boolean {
  return table.size < MAX_DEFINED_NAMES;
}

// ---------------------------------------------------------------------------
// Definitions
// ---------------------------------------------------------------------------

/** Puts the sheet on every reference without one, and makes every reference absolute when `absolute` (the print area and titles: no cell they could be relative to). */
function qualify(node: ParsedFormulaNode, sheetName: string, absolute: boolean): void {
  const fix = (ref: CellReference): void => {
    if (ref.sheetName === undefined) ref.sheetName = sheetName;
    if (absolute) {
      ref.rowAbsolute = true;
      ref.colAbsolute = true;
    }
  };
  if (node.cellRef) fix(node.cellRef);
  if (node.rangeRef) {
    fix(node.rangeRef.start);
    fix(node.rangeRef.end);
  }
  node.args?.forEach((arg) => qualify(arg, sheetName, absolute));
  if (node.left) qualify(node.left, sheetName, absolute);
  if (node.right) qualify(node.right, sheetName, absolute);
}

/**
 * Whether a definition has a reference that is not absolute (`Sheet1!A1`, `$A1`, `Sheet1!A:A`). Excel reads such a reference relative to the active cell
 * (the cell a formula using the name is on), which the editor has no notion of: it keeps such a name as text only. A whole column's row part and a whole
 * row's column part are not looked at (they name no cell).
 */
export function hasRelativeReference(node: ParsedFormulaNode): boolean {
  const stack: ParsedFormulaNode[] = [node];
  while (stack.length > 0) {
    const n = stack.pop() as ParsedFormulaNode;
    if (n.cellRef && (!n.cellRef.rowAbsolute || !n.cellRef.colAbsolute)) return true;
    const range = n.rangeRef;
    if (range) {
      const rowsCount = range.whole !== 'column';
      const colsCount = range.whole !== 'row';
      for (const ref of [range.start, range.end]) if ((rowsCount && !ref.rowAbsolute) || (colsCount && !ref.colAbsolute)) return true;
    }
    if (n.args) stack.push(...n.args);
    if (n.left) stack.push(n.left);
    if (n.right) stack.push(n.right);
  }
  return false;
}

/** The parse of a definition: a list of references with commas (`Sheet1!$1:$2,Sheet1!$A:$A`, how print titles are written) is read as a union; undefined when the engine cannot read it. */
export function parseDefinition(parser: FormulaParser, text: string): ParsedFormulaNode | undefined {
  const parsed = parser.parse(text);
  if (!parsed.error) return parsed.ast;
  const wrapped = parser.parse(`(${text})`);
  return wrapped.error || wrapped.ast.type !== 'operator' || wrapped.ast.operator !== ',' ? undefined : wrapped.ast;
}

/**
 * Reads the text a name refers to into a stable-id AST, or undefined when the formula engine cannot read it (a syntax it does not know,
 * a structured or external reference) or it has a relative reference (see `hasRelativeReference`). A reference without a sheet is on `home`
 * (the sheet the name is local to, or the first sheet). `builtin` (the print area and titles): no formula reads these, so there is no active
 * cell a reference could be relative to, and a relative reference (`Sheet1!A1:B2`, how some programs write a print area) is the absolute one.
 */
export function buildNameAst(parser: FormulaParser, text: string, resolver: SheetResolver, home: Sheet, builtin = false): StableFormulaNode | undefined {
  const ast = parseDefinition(parser, text);
  if (ast === undefined || (!builtin && hasRelativeReference(ast))) return undefined;
  qualify(ast, home.name, builtin);
  return toStableAst(ast, resolver, home, 0, 0);
}

/**
 * A definition with every reference to a sheet that is not there (`exists` says so) replaced by `#REF!` (a 3D reference with a missing end too), in
 * one pass; `first` is the first such sheet name (undefined when there is none, and then `ast` is the tree given).
 */
export function refsToMissingSheets(root: StableFormulaNode, exists: (sheetName: string) => boolean): { ast: StableFormulaNode; first: string | undefined } {
  const known = new Map<string, boolean>();
  let first: string | undefined;
  const missing = (name: string | undefined): boolean => {
    if (name === undefined) return false;
    let there = known.get(name);
    if (there === undefined) known.set(name, (there = exists(name)));
    if (!there && first === undefined) first = name;
    return !there;
  };
  const visit = (node: StableFormulaNode): StableFormulaNode => {
    if (missing(node.cellRef?.sheetName) || missing(node.rangeRef?.start.sheetName) || missing(node.rangeRef?.end.sheetName) || missing(node.sheetEnd) || (node.type === 'variable' && missing(node.scope))) {
      return { type: 'error', value: '#REF!' };
    }
    let out = node;
    const own = (): StableFormulaNode => (out === node ? (out = { ...node }) : out);
    if (node.args) {
      const args = node.args.map(visit);
      if (args.some((arg, i) => arg !== (node.args as StableFormulaNode[])[i])) own().args = args;
    }
    for (const side of ['left', 'right'] as const) {
      const child = node[side];
      const next = child && visit(child);
      if (next !== child) own()[side] = next;
    }
    return out;
  };
  return { ast: visit(root), first };
}

/** The text of a definition as the file stores it: a union is not wrapped in parentheses. */
export function nameText(rendered: string): string {
  const text = rendered.startsWith('=') ? rendered.slice(1) : rendered;
  return text.startsWith('(') && text.endsWith(')') && isUnionText(text) ? text.slice(1, -1) : text;
}

/** Whether the text is a parenthesised list `(a,b,...)` whose first parenthesis closes at the end (so removing the pair leaves the list). */
function isUnionText(text: string): boolean {
  let depth = 0;
  let quote = '';
  let comma = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quote !== '') {
      if (ch === quote) quote = '';
      continue;
    }
    if (ch === '"' || ch === "'") quote = ch;
    else if (ch === '(') depth++;
    else if (ch === ',' && depth === 1) comma = true;
    else if (ch === ')' && --depth === 0) return i === text.length - 1 && comma;
  }
  return false;
}

// ---------------------------------------------------------------------------
// Resolution in a formula
// ---------------------------------------------------------------------------

/** How many names one evaluation of a formula may expand, and how deep names may refer to names: a chain of names that double (`A=B+B`, `B=C+C`...) must not cost 2^n. */
const MAX_EXPANSIONS = 256;
const MAX_NAME_DEPTH = 32;

export interface NameExpansionContext {
  table: DefinedNameTable;
  /** The id of the sheet with this (effective) name, or undefined. */
  sheetIdOf(name: string): string | undefined;
  /** The evaluator's tree of an entry's definition (its references as positions); throws `StableRefDeletedError` when a reference is gone. */
  numeric(entry: NameEntry): ParsedFormulaNode;
}

/** The entry a `variable` node means, `'ref'` when it names a sheet that is not there (`Gone!Total`), undefined when there is no such name. */
export function lookupName(node: { value?: unknown; scope?: string }, formulaSheetId: string | undefined, ctx: Pick<NameExpansionContext, 'table' | 'sheetIdOf'>): NameEntry | 'ref' | undefined {
  const name = String(node.value);
  if (node.scope === undefined) return ctx.table.resolve(name, formulaSheetId);
  const id = ctx.sheetIdOf(node.scope);
  return id === undefined ? 'ref' : ctx.table.resolve(name, id);
}

/**
 * The tree of a formula with every defined name replaced by what it refers to (a reference, a constant or a formula), so the evaluator
 * sees plain references. A name that is not there, one the engine cannot read, a cycle (`A` refers to `B` refers to `A`) and an expansion
 * past the limits stay a name and evaluate to `#NAME?`; a name with a deleted reference or sheet is `#REF!`. Returns `root` itself when it
 * names nothing.
 */
export function expandNames(root: ParsedFormulaNode, formulaSheetId: string | undefined, ctx: NameExpansionContext): ParsedFormulaNode {
  let left = MAX_EXPANSIONS;
  const visit = (node: ParsedFormulaNode, chain: readonly string[]): ParsedFormulaNode => {
    if (node.type === 'variable') {
      const found = lookupName(node, formulaSheetId, ctx);
      if (found === 'ref') return { type: 'error', value: '#REF!' };
      if (found === undefined || found.ast === undefined) return node;
      const key = nameKey(found.name, found.scope);
      if (chain.includes(key) || chain.length >= MAX_NAME_DEPTH || left <= 0) return node;
      left--;
      let body: ParsedFormulaNode;
      try {
        body = ctx.numeric(found);
      } catch (e) {
        if (e instanceof StableRefDeletedError) return { type: 'error', value: '#REF!' };
        throw e;
      }
      return visit(body, [...chain, key]);
    }
    let out = node;
    const own = (): ParsedFormulaNode => (out === node ? (out = { ...node }) : out);
    if (node.args) {
      const args = node.args.map((arg) => visit(arg, chain));
      if (args.some((arg, i) => arg !== (node.args as ParsedFormulaNode[])[i])) own().args = args;
    }
    for (const side of ['left', 'right'] as const) {
      const child = node[side];
      const next = child && visit(child, chain);
      if (next !== child) own()[side] = next;
    }
    return out;
  };
  return visit(root, []);
}
