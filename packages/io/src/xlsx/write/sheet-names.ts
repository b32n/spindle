import { NOT_XML } from '../xml';

// ---------------------------------------------------------------------------
// The names the file format allows for a sheet: 1 to 31 characters, none of `[ ] : * ? / \`, not starting or ending with an apostrophe, not
// "History", and no two alike without regard to case (Excel compares by upper-casing). The editor's export (`sheets-core`, `exportSheetNames`)
// makes each name fit before it calls the writer and rewrites the formulas that name a sheet; this is the same rule for a caller that does
// not, so the writer never writes a package Excel repairs. A name that changes is told to the caller.
// ---------------------------------------------------------------------------

export const SHEET_NAME_MAX = 31;

/** Cut to at most `SHEET_NAME_MAX` code units without splitting a surrogate pair. */
function truncate(name: string, max: number): string {
  if (name.length <= max) return name;
  const last = name.charCodeAt(max - 1);
  return name.slice(0, last >= 0xd800 && last <= 0xdbff ? max - 1 : max);
}

const NOT_XML_ALL = new RegExp(NOT_XML.source, 'g');

/** `name` with what the format forbids replaced or cut: `_` for a forbidden character or one XML cannot hold, no apostrophe at either end, `Sheet` for nothing, `History_` for the reserved name. */
function sanitize(name: string): string {
  const unquoted = (s: string): string => s.replace(/^'+|'+$/g, '');
  let out = unquoted(truncate(unquoted(name.replace(/[[\]:*?/\\]/g, '_').replace(NOT_XML_ALL, '_')), SHEET_NAME_MAX));
  if (out.trim() === '') out = 'Sheet';
  if (out.toUpperCase() === 'HISTORY') out += '_';
  return out;
}

export interface FileSheetNames {
  names: string[];
  /** Names that were changed (the model's name and the file's). */
  renamed: Array<{ from: string; to: string }>;
}

/** The names of the sheets as the file has them, in the order given; a name already fine is not touched. */
export function fileSheetNames(modelNames: readonly unknown[]): FileSheetNames {
  const taken = new Set<string>();
  const names: string[] = [];
  const renamed: FileSheetNames['renamed'] = [];
  for (const raw of modelNames) {
    const from = typeof raw === 'string' ? raw : '';
    const base = sanitize(from);
    let to = base;
    for (let n = 2; taken.has(to.toUpperCase()); n++) {
      const suffix = ` (${n})`;
      to = truncate(base, SHEET_NAME_MAX - suffix.length) + suffix;
    }
    taken.add(to.toUpperCase());
    names.push(to);
    if (to !== from) renamed.push({ from, to });
  }
  return { names, renamed };
}
