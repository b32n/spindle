// ---------------------------------------------------------------------------
// The rules for the names of sheets that the file format sets, in ONE place for the editor (`sheets-core`: the model's names, the export's names
// and the formulas that use them) and for the XLSX reader and writer (`io`): a name has 1 to 31 UTF-16 code units, none of `[ ] : * ? / \`, no
// apostrophe at either end, is not "History", and differs from every other name without regard to case. Two names are one name when their
// upper-cased forms are equal (Excel's rule), and the export also keeps apart names that a reader which lower-cases them would join.
// ---------------------------------------------------------------------------

/** The longest name Excel accepts for a sheet (UTF-16 code units). */
export const SHEET_NAME_MAX = 31;

/**
 * The key two sheet names are compared by: Excel's invariant upper-casing (`ß` and `SS` are one name, `σ` `ς` and `Σ` are one name, `İ` is not
 * `i̇`). Not locale-dependent, so every peer folds a name alike. Trailing spaces count (`a` and `a ` are two names).
 */
export const foldSheetName = (name: string): string => name.toUpperCase();

/** `name` followed by `suffix`, with the end of `name` cut so the result has at most `SHEET_NAME_MAX` code units (a surrogate pair is never split). */
export function withSuffix(name: string, suffix: string): string {
  const room = SHEET_NAME_MAX - suffix.length;
  if (name.length <= room) return name + suffix;
  let cut = room;
  const last = name.charCodeAt(cut - 1);
  if (last >= 0xd800 && last <= 0xdbff) cut--;
  return name.slice(0, cut) + suffix;
}

/** Characters XML 1.0 cannot hold in an attribute (controls other than tab, line feed and carriage return, the two non-characters, a lone surrogate half). */
// eslint-disable-next-line no-control-regex -- the point of the expression: the characters XML 1.0 forbids
const NOT_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;

/** `name` with what the file format forbids replaced or cut: `_` for a forbidden character or one XML cannot hold, no apostrophe at either end, `Sheet` for nothing, `History_` for the reserved name. */
function sanitize(name: string): string {
  const unquoted = (s: string): string => s.replace(/^'+|'+$/g, '');
  // (the cut can leave an apostrophe at the end, so the apostrophes are taken off again)
  let out = unquoted(withSuffix(unquoted(name.replace(/[[\]:*?/\\]/g, '_').replace(NOT_XML, '_')), ''));
  if (out.trim() === '') out = 'Sheet';
  if (out.toUpperCase() === 'HISTORY') out += '_';
  return out;
}

/** The names of the sheets as the file has them, and the ones that changed (`from` is the model's name). */
export interface FileSheetNames {
  names: string[];
  renamed: Array<{ from: string; to: string }>;
}

/**
 * The names of the sheets as the file has them, in the order given: each made to fit (a value that is not text is an empty name), twins kept apart with
 * ` (2)`, ` (3)`, ... within 31 characters in both foldings (Excel upper-cases, and readers that lower-case names lower-case), a name that already fits
 * not touched. The export of the editor, the writer of the package and the formulas that name a sheet all take their names from here.
 */
export function fileSheetNames(modelNames: readonly unknown[]): FileSheetNames {
  const upper = new Set<string>();
  const lower = new Set<string>();
  const taken = (name: string): boolean => upper.has(foldSheetName(name)) || lower.has(name.toLowerCase());
  const names: string[] = [];
  const renamed: FileSheetNames['renamed'] = [];
  for (const raw of modelNames) {
    const from = typeof raw === 'string' ? raw : '';
    const base = sanitize(from);
    let to = base;
    for (let n = 2; taken(to); n++) to = withSuffix(base, ` (${n})`);
    upper.add(foldSheetName(to));
    lower.add(to.toLowerCase());
    names.push(to);
    if (to !== from) renamed.push({ from, to });
  }
  return { names, renamed };
}
