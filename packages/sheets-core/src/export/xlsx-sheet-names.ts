import { foldSheetName, withSuffix, SHEET_NAME_MAX } from '../sheet-names';
import { sheetPrefix } from '../formula-parser/stable-ast';
import { tokenizeLenient } from '../formula-parser/tokenizer';

// The names Excel's file format allows for a sheet: 1 to 31 characters, none of `[ ] : * ? / \`, not starting or ending with an
// apostrophe, not "History", and no two alike without regard to case. The editor's model holds the names as typed (it keeps a peer's
// or an old document's name as it is), so the export makes each name fit; a name that changes is reported, and the formulas in the file
// use the names the file has.

/** The exported names, in the order of `names`, and the ones that changed (`from` is the model's name). */
export interface ExportedSheetNames {
  names: string[];
  renamed: Array<{ from: string; to: string }>;
}

/** Cut to at most `SHEET_NAME_MAX` code units without splitting a surrogate pair. */
function truncate(name: string): string {
  if (name.length <= SHEET_NAME_MAX) return name;
  let cut = SHEET_NAME_MAX;
  const last = name.charCodeAt(cut - 1);
  if (last >= 0xd800 && last <= 0xdbff) cut--;
  return name.slice(0, cut);
}

/** `name` with what the file format forbids replaced or cut: `_` for a forbidden character, no apostrophe at either end, `Sheet` for nothing, `History_` for the reserved name. */
function sanitize(name: string): string {
  const unquoted = (s: string): string => s.replace(/^'+|'+$/g, '');
  let out = truncate(unquoted(name.replace(/[[\]:*?/\\]/g, '_')));
  out = unquoted(out);
  if (out.trim() === '') out = 'Sheet';
  if (out.toUpperCase() === 'HISTORY') out += '_';
  return out;
}

export function exportSheetNames(modelNames: readonly string[]): ExportedSheetNames {
  // Excel compares names by upper-casing, and readers that lower-case them by lower-casing: a name is free when neither folding has met it
  const upper = new Set<string>();
  const lower = new Set<string>();
  const taken = (name: string): boolean => upper.has(foldSheetName(name)) || lower.has(name.toLowerCase());
  const names: string[] = [];
  const renamed: ExportedSheetNames['renamed'] = [];
  for (const from of modelNames) {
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

/**
 * `formula` with the sheet prefixes that name a sheet in `renames` (folded model name to exported name) rewritten to the exported name.
 * Only the prefixes are touched: every other byte is copied as written. An external workbook's sheet (`[1]Sheet1!A1`) is not one of ours.
 */
export function renameSheetsInFormulaText(formula: string, renames: ReadonlyMap<string, string>): string {
  if (renames.size === 0 || !formula.includes('!')) return formula;
  const base = formula.startsWith('=') ? 1 : 0;
  const text = base ? formula.slice(1) : formula;
  const tokens = tokenizeLenient(text);
  let out = '';
  let at = 0;
  for (let k = 0; k < tokens.length - 1; k++) {
    const token = tokens[k];
    if (token.kind !== 'sheet') continue;
    const external = k > 0 && tokens[k - 1].kind === 'raw' && (tokens[k - 1] as { end: number }).end === token.pos;
    if (external) continue;
    const start = renames.get(foldSheetName(token.start));
    const end = token.end === undefined ? undefined : renames.get(foldSheetName(token.end));
    if (start === undefined && end === undefined) continue;
    let to = tokens[k + 1].pos;
    while (/\s/.test(text[to - 1])) to--;
    out += text.slice(at, token.pos) + sheetPrefix(start ?? token.start, token.end === undefined ? undefined : (end ?? token.end));
    at = to;
  }
  return (base ? '=' : '') + out + text.slice(at);
}
