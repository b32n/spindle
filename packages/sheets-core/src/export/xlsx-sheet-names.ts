import { fileSheetNames, foldSheetName, type FileSheetNames } from '@b32nio/spindle-shared';
import { sheetPrefix } from '../formula-parser/stable-ast';
import { tokenizeLenient } from '../formula-parser/tokenizer';

// The names Excel's file format allows for a sheet: the rules are `fileSheetNames` of `@b32nio/spindle-shared`, the same function the package writer
// uses, so the names in the formulas of the file are the names in `workbook.xml`. The editor's model holds the names as typed (it keeps a peer's
// or an old document's name as it is), so the export makes each name fit; a name that changes is reported, and the formulas in the file
// use the names the file has.

/** The exported names, in the order of `names`, and the ones that changed (`from` is the model's name). */
export type ExportedSheetNames = FileSheetNames;

export const exportSheetNames = (modelNames: readonly string[]): ExportedSheetNames => fileSheetNames(modelNames);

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
