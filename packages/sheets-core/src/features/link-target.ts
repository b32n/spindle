import { columnLabelToIndex } from '../formula-parser/cell-reference';
import type { CellHyperlink, Range } from '../types';
import type { WorkbookImpl } from '../workbook';

// ---------------------------------------------------------------------------
// Where an internal link goes (S10). A link's `location` is text from a file: a cell or range (`B3`, `$B$3:C5`), a sheet-qualified one
// (`Sheet2!A1`, `'My Sheet'!A1:B2`; a quote inside a name is doubled) or a defined name. It is resolved when the link is followed, not
// when it is read: the sheet may be renamed, or the name added, in between. A place that is not there is said so, never guessed.
// ---------------------------------------------------------------------------

/** What the editor needs to resolve a location: a window on the workbook. */
export interface LinkWorld {
  /** The id of the sheet with this name (compared as sheet names are), or `undefined`. */
  sheetIdByName(name: string): string | undefined;
  /** Whether the sheet has a tab (a hidden sheet is not a place to go to). */
  isVisible(sheetId: string): boolean;
  /** The size of the sheet, in rows and columns. */
  extent(sheetId: string): { rows: number; cols: number };
  /** What the defined name `name` refers to as a formula text from the point of view of `sheetId`, or `undefined` when there is no such name. */
  nameRefersTo(name: string, sheetId: string): string | undefined;
}

export type LinkDestination =
  | { kind: 'external'; url: string }
  | { kind: 'internal'; sheetId: string; range: Range }
  /** The place cannot be gone to; `message` says why, for a person. */
  | { kind: 'missing'; message: string };

const REF = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/;

function parseRef(text: string): Range | undefined {
  const m = REF.exec(text.trim());
  if (m === null) return undefined;
  const c1 = columnLabelToIndex(m[1].toUpperCase());
  const r1 = Number(m[2]) - 1;
  const c2 = m[3] === undefined ? c1 : columnLabelToIndex(m[3].toUpperCase());
  const r2 = m[4] === undefined ? r1 : Number(m[4]) - 1;
  if (r1 < 0 || r2 < 0 || c1 < 0 || c2 < 0) return undefined;
  return { startRow: Math.min(r1, r2), endRow: Math.max(r1, r2), startCol: Math.min(c1, c2), endCol: Math.max(c1, c2) };
}

/** `Sheet2!A1` as `['Sheet2', 'A1']`, `'It''s'!B2` as `["It's", 'B2']`, `A1` as `[undefined, 'A1']`; the split is at the last `!` outside quotes. */
function splitSheet(text: string): [string | undefined, string] {
  if (text.startsWith("'")) {
    let name = '';
    for (let i = 1; i < text.length; i++) {
      if (text[i] === "'") {
        if (text[i + 1] === "'") {
          name += "'";
          i++;
        } else return text[i + 1] === '!' ? [name, text.slice(i + 2)] : [undefined, text];
      } else name += text[i];
    }
    return [undefined, text];
  }
  const bang = text.lastIndexOf('!');
  return bang < 0 ? [undefined, text] : [text.slice(0, bang), text.slice(bang + 1)];
}

/**
 * Where `link` goes from a cell of the sheet `home`. An external link gives its address (it is never changed here); an internal one gives the sheet
 * and the range, clamped to the sheet, or says what is missing.
 */
export function resolveLink(world: LinkWorld, home: string, link: CellHyperlink): LinkDestination {
  if (typeof link === 'string') return { kind: 'external', url: link };
  if ('url' in link) return { kind: 'external', url: link.url };
  return resolveLocation(world, home, link.location, 0);
}

function resolveLocation(world: LinkWorld, home: string, location: string, depth: number): LinkDestination {
  const [sheetName, rest] = splitSheet(location.trim());
  let sheetId = home;
  if (sheetName !== undefined) {
    const found = world.sheetIdByName(sheetName);
    if (found === undefined) return { kind: 'missing', message: `The sheet "${sheetName.slice(0, 40)}" is not in this workbook.` };
    sheetId = found;
  }
  const range = parseRef(rest);
  if (range === undefined) {
    // a defined name (one level: a name that refers to another name is not followed any further)
    const refersTo = sheetName === undefined && depth === 0 ? world.nameRefersTo(rest.trim(), home) : undefined;
    if (refersTo === undefined) return { kind: 'missing', message: sheetName === undefined ? `"${rest.trim().slice(0, 40)}" is not a cell, a range or a name of this workbook.` : `"${rest.trim().slice(0, 40)}" is not a cell or a range.` };
    const target = refersTo.trim().replace(/^=/, '');
    if (!target.includes('!') || /[(),+\-*/&<>=^]/.test(target.replace(/'[^']*'/g, ''))) return { kind: 'missing', message: `The name "${rest.trim().slice(0, 40)}" does not refer to a cell or a range.` };
    return resolveLocation(world, home, target, depth + 1);
  }
  if (!world.isVisible(sheetId)) return { kind: 'missing', message: 'The sheet is hidden.' };
  const { rows, cols } = world.extent(sheetId);
  if (range.startRow >= rows || range.startCol >= cols) return { kind: 'missing', message: 'That place is outside the sheet.' };
  return { kind: 'internal', sheetId, range: { ...range, endRow: Math.min(range.endRow, rows - 1), endCol: Math.min(range.endCol, cols - 1) } };
}

/** The window on a workbook that `resolveLink` needs. */
export function linkWorldOf(workbook: WorkbookImpl): LinkWorld {
  return {
    sheetIdByName: (name) => workbook.getSheetIdByName(name),
    isVisible: (id) => workbook.isSheetVisible(id),
    extent: (id) => {
      const sheet = workbook.getSheet(id);
      return { rows: sheet.rowCount, cols: sheet.colCount };
    },
    nameRefersTo: (name, sheetId) => workbook.resolveDefinedName(name, sheetId)?.refersTo,
  };
}
