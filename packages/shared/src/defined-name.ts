// Names of defined names (named ranges): the rules of the file format and of Excel, shared by the XLSX reader and writer and by the sheet model so
// they accept and refuse the same names. Pure functions, no state; every input is untrusted text.

/** The longest defined name Excel accepts (UTF-16 code units). */
export const DEFINED_NAME_MAX_LENGTH = 255;

/** The longest formula text (what a name refers to) the model keeps: the formula parser's own limit. */
export const DEFINED_NAME_MAX_REFERS_TO = 8192;

/** The most defined names a workbook holds (a file with more keeps the first ones and says so; a peer's names past it are ignored). */
export const MAX_DEFINED_NAMES = 20_000;

/** The reserved prefix of the names Excel makes for its own use (`_xlnm.Print_Area`). */
export const BUILTIN_NAME_PREFIX = '_xlnm.';

/** The built-in names the editor keeps (always local to a sheet). */
export const PRINT_AREA_NAME = '_xlnm.Print_Area';
export const PRINT_TITLES_NAME = '_xlnm.Print_Titles';

/**
 * The key two names are compared by: the same invariant upper-casing sheet names use (`foldSheetName` of the sheet model), so `ß` and `SS`
 * are one name and no locale is consulted. Names are unique in a scope without regard to case.
 */
export function foldDefinedName(name: string): string {
  return name.toUpperCase();
}

/** Whether `name` is one of the two built-in names the editor keeps (any case, as Excel compares them). */
export function isKeptBuiltinName(name: string): boolean {
  const key = foldDefinedName(name);
  return key === foldDefinedName(PRINT_AREA_NAME) || key === foldDefinedName(PRINT_TITLES_NAME);
}

/** The name as Excel writes it: `_xlnm.Print_Area` and `_xlnm.Print_Titles` for the two built-ins the editor keeps in any case, any other name unchanged. */
export function canonicalDefinedName(name: string): string {
  const key = foldDefinedName(name);
  return key === foldDefinedName(PRINT_AREA_NAME) ? PRINT_AREA_NAME : key === foldDefinedName(PRINT_TITLES_NAME) ? PRINT_TITLES_NAME : name;
}

/** Whether `name` starts with the reserved prefix (so a name the user types may not). */
export function hasBuiltinPrefix(name: string): boolean {
  return name.slice(0, BUILTIN_NAME_PREFIX.length).toUpperCase() === BUILTIN_NAME_PREFIX.toUpperCase();
}

const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;

/** A column label (`A` to `XFD`) as its 1-based number, or 0 for anything else. */
function columnNumber(label: string): number {
  let n = 0;
  for (let i = 0; i < label.length; i++) n = n * 26 + (label.charCodeAt(i) & 31);
  return n;
}

// (anchored, no nesting: nothing here backtracks)
const A1_LIKE = /^([A-Za-z]{1,3})([0-9]{1,8})$/;
const R1C1_LIKE = /^[Rr]([0-9]{0,8})(?:[Cc]([0-9]{0,8}))?$|^[Cc]([0-9]{0,8})$/;

/**
 * Whether the text reads as a cell: `A1`, `XFD1048576` (a column up to XFD and a row up to 1,048,576), or the R1C1 forms `R`, `C`, `R1`, `C5`,
 * `RC`, `R1C1`. Excel refuses such a name, because a formula would read it as the cell.
 */
export function looksLikeCellReference(name: string): boolean {
  const a1 = A1_LIKE.exec(name);
  if (a1) {
    const col = columnNumber(a1[1].toUpperCase());
    const row = Number(a1[2]);
    return col >= 1 && col <= MAX_COL && row >= 1 && row <= MAX_ROW;
  }
  const rc = R1C1_LIKE.exec(name);
  if (!rc) return false;
  const row = rc[1];
  const col = rc[2] ?? rc[3];
  // a number past the grid is not a cell (R1048577 is a name), `R0` and `C0` are not cells either
  if (row !== undefined && row !== '' && (Number(row) < 1 || Number(row) > MAX_ROW)) return false;
  if (col !== undefined && col !== '' && (Number(col) < 1 || Number(col) > MAX_COL)) return false;
  return true;
}

// the first character: a letter, `_` or `\`; the others: letters, digits, `_` and `.` (what the formula tokenizer reads as one name)
const NAME_SHAPE = /^[\p{L}_\\][\p{L}\p{N}_.]*$/u;

/** Why a name is refused (`undefined`: it is valid). */
export type DefinedNameProblem = 'empty' | 'tooLong' | 'invalidCharacters' | 'cellReference' | 'reserved';

/**
 * Checks a name a user types or a file or a peer gives: 1 to 255 characters, starts with a letter, `_` or `\`, then letters, digits, `_` and
 * `.`; not a cell address (`A1`, `R1C1`, `R`, `C`); not `TRUE` or `FALSE`; not the reserved `_xlnm.` prefix (the built-in names are made by
 * the editor and the reader, not typed). Returns the first problem found.
 */
export function definedNameProblem(name: unknown): DefinedNameProblem | undefined {
  if (typeof name !== 'string' || name.length === 0) return 'empty';
  if (name.length > DEFINED_NAME_MAX_LENGTH) return 'tooLong';
  if (!NAME_SHAPE.test(name)) return 'invalidCharacters';
  if (hasBuiltinPrefix(name)) return 'reserved';
  if (looksLikeCellReference(name)) return 'cellReference';
  const key = foldDefinedName(name);
  if (key === 'TRUE' || key === 'FALSE') return 'reserved';
  return undefined;
}

/** A sentence for a problem (for a dialog; the text is stable). */
export function describeDefinedNameProblem(problem: DefinedNameProblem): string {
  switch (problem) {
    case 'empty':
      return 'Enter a name.';
    case 'tooLong':
      return `A name has at most ${DEFINED_NAME_MAX_LENGTH} characters.`;
    case 'invalidCharacters':
      return 'A name starts with a letter, an underscore or a backslash and has only letters, digits, periods and underscores.';
    case 'cellReference':
      return 'A name cannot look like a cell reference (A1, R1C1, R, C).';
    default:
      return 'This name is reserved.';
  }
}

/** Whether `name` is valid for a built-in name or a typed one: the built-ins the editor keeps, or a name `definedNameProblem` accepts. */
export function isStorableDefinedName(name: unknown): name is string {
  return typeof name === 'string' && (isKeptBuiltinName(name) || definedNameProblem(name) === undefined);
}

/**
 * What a host says about one defined name of a file: `false` when it keeps the name only as text (it cannot calculate the definition),
 * `'relative'` when it keeps the name as text only because the definition has a relative reference (`Sheet1!A1`: Excel reads it relative to the
 * active cell, the editor has no such cell), `true` when it can calculate it and the definition uses no other name, else the upper-cased
 * (`foldDefinedName`) names the definition uses.
 */
export type DefinedNameSupport = boolean | 'relative' | readonly string[];

/**
 * The names a formula can use and still be calculated: every definition of the name is supported, and so is every name it uses, in turn
 * (a name that is not in the list, one that is kept as text only, and a cycle are not). Names are compared by `foldDefinedName`, whatever
 * their scope (a formula on one sheet may mean the workbook's name or the sheet's: the answer must hold for both). Linear in the size of the
 * input: each name is looked at once, so a hostile list of names that refer to each other costs no more than one that does not.
 */
export function usableDefinedNames(defs: ReadonlyArray<{ name: string; support: DefinedNameSupport }>): Set<string> {
  interface Node {
    bad: boolean;
    deps: Set<string>;
    users: string[];
    waiting: number;
  }
  const nodes = new Map<string, Node>();
  const nodeOf = (key: string): Node => {
    let node = nodes.get(key);
    if (!node) nodes.set(key, (node = { bad: false, deps: new Set(), users: [], waiting: 0 }));
    return node;
  };
  for (const { name, support } of defs) {
    const node = nodeOf(foldDefinedName(name));
    if (support === false || support === 'relative') node.bad = true;
    else if (support !== true) for (const dep of support) node.deps.add(dep);
  }
  const ready: string[] = [];
  for (const [key, node] of nodes) {
    node.waiting = node.deps.size;
    for (const dep of node.deps) nodes.get(dep)?.users.push(key);
    if (!node.bad && node.waiting === 0) ready.push(key);
  }
  // a dependency that is no name stays waited for, so its user is never ready; so does every member of a cycle
  const usable = new Set<string>();
  while (ready.length > 0) {
    const key = ready.pop() as string;
    usable.add(key);
    for (const user of (nodes.get(key) as Node).users) {
      const next = nodes.get(user) as Node;
      if (--next.waiting === 0 && !next.bad) ready.push(user);
    }
  }
  return usable;
}
