// What a workbook keeps, put together as it is now (S15): each sheet's elements and each kept part whose text holds ranges, with those ranges where the rows and
// columns of the sheets are, and everything that could not follow told. The same function gives the export what it writes, the indicator what it lists and
// `onWarning` the lines it gets, so all three say the same, from the order maps of the sheets (which every peer of a room has).

import type { XlsxOpaqueSheet } from '@b32nio/spindle-shared/export/xlsx';
import { filterHiddenRowsOf } from './features/filter';
import { heirKey, resolveLine } from './kept-heirs';
import { objectLabel, objectRange, objectsOffTheRecord, objectsWithBadSpans, patchDrawing, patchesFor, type DrawingPatch, type SheetObject } from './objects';
import { resolveSheetOpaqueNoted, stayPut, type KeptNote } from './opaque';
import { resolveRefs, type RefResolveEnv } from './opaque-refs';
import type { SheetImpl } from './sheet';
import type { WorkbookImpl } from './workbook';

/** The id of the loss and of the warning for kept content that did not follow the rows and columns of its sheet (or was left out). */
export const KEPT_ANCHOR_ID = 'xlsx.package.keptAnchor';

export interface KeptNoteAt extends KeptNote {
  /** Where it is: `sheet "Data"` or `part xl/tables/table1.xml`. */
  where: string;
  /** The sheet it is of, when it is of one (the indicator lists it there). */
  sheetId?: string;
}

export interface KeptResolved {
  /** Each sheet's kept elements as they are written now, by sheet id. */
  sheets: Map<string, XlsxOpaqueSheet>;
  /** The text of each kept part that changed (a range moved), by part name. */
  partTexts: Map<string, string>;
  notes: KeptNoteAt[];
}

const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
const decoded = new WeakMap<Uint8Array, string | null>();

/** The text of a part's bytes (UTF-8, a byte order mark kept as a character so the places in it stay valid), or `undefined` when they are not text. */
export function partText(bytes: Uint8Array): string | undefined {
  let text = decoded.get(bytes);
  if (text === undefined) {
    try {
      text = decoder.decode(bytes);
    } catch {
      text = null;
    }
    decoded.set(bytes, text);
  }
  return text ?? undefined;
}

/** How many anchors of a sheet's drawing the editor does not move: the ones that are not objects, and the whole drawing of a document saved before objects were read (it says neither). */
export function unmovedDrawing(sheet: SheetImpl): number {
  if (sheet.config.opaque?.fragments.some((f) => f.element === 'drawing') !== true) return 0;
  return sheet.config.objectsRest ?? (sheet.config.objects === undefined ? 1 : 0);
}

export const short = (name: string): string => (name.length > 64 ? `${name.slice(0, 63)}…` : name);

/** The environment the resolving of ranges looks things up in: sheets by id, with the name each has in the file. */
export function resolveEnv(workbook: WorkbookImpl, fileNames?: ReadonlyMap<string, string>): RefResolveEnv {
  const sheet = (id: string): SheetImpl | undefined => workbook.sheets.get(id) as SheetImpl | undefined;
  return {
    fileName: (id) => {
      const s = sheet(id);
      return s === undefined ? undefined : (fileNames?.get(id) ?? s.name);
    },
    rowIndex: (id, line, toward) => {
      const s = sheet(id);
      return s === undefined ? undefined : toward === undefined ? s.getRowIndex(line) : resolveLine(s.config.keptHeirs, 'row', line, toward, (x) => s.getRowIndex(x));
    },
    deleted: (id, axis, line) => sheet(id)?.config.keptHeirs?.has(heirKey(axis, line)) === true,
    colIndex: (id, line, toward) => {
      const s = sheet(id);
      return s === undefined ? undefined : toward === undefined ? s.getColIndex(line) : resolveLine(s.config.keptHeirs, 'col', line, toward, (x) => s.getColIndex(x));
    },
  };
}

/** `fileNames` are the names the sheets have in the file when they differ from the editor's (by sheet id). */
export function resolveKept(workbook: WorkbookImpl, fileNames?: ReadonlyMap<string, string>): KeptResolved {
  const env = resolveEnv(workbook, fileNames);
  const out: KeptResolved = { sheets: new Map(), partTexts: new Map(), notes: [] };
  const edited = new Map<string, boolean>();
  for (const sheet of workbook.sheets.values()) {
    const impl = sheet as SheetImpl;
    const data = impl.config.opaque;
    if (data === undefined) continue;
    edited.set(sheet.id, (data.edits ?? 0) > 0);
    const done = resolveSheetOpaqueNoted(impl, data, { env, sheetId: sheet.id });
    out.sheets.set(sheet.id, done.sheet);
    for (const n of done.notes) out.notes.push({ ...n, where: `sheet "${short(fileNames?.get(sheet.id) ?? sheet.name)}"`, sheetId: sheet.id });
  }
  // the objects of the drawings (S16): each where its cells are now; the text of a drawing is written again with the corners that moved
  const patches = new Map<string, Array<{ patch: DrawingPatch; object: SheetObject }>>();
  // (every object of a drawing, moved or not: the spans of all of them are checked together, because a span a peer pointed at another object's corner is a wrong place for that object too)
  const placed = new Map<string, Map<SheetObject, { where: string; sheetId: string; told: boolean }>>();
  for (const sheet of workbook.sheets.values()) {
    const impl = sheet as SheetImpl;
    const where = `sheet "${short(fileNames?.get(sheet.id) ?? sheet.name)}"`;
    if (edited.get(sheet.id) === true && unmovedDrawing(impl) > 0) out.notes.push({ what: 'drawing objects that are not modelled', range: '', reason: 'stays', where, sheetId: sheet.id });
    // (the rows the filters hide are hidden in the file this writes, so the corners are worked out with them hidden)
    for (const resolved of impl.getResolvedObjects(filterHiddenRowsOf(impl, workbook))) {
      if (resolved.moved !== undefined) out.notes.push({ what: objectLabel(resolved.object), range: objectRange(resolved.object), reason: 'moved', where, sheetId: sheet.id });
      if (resolved.stays !== undefined) out.notes.push({ what: objectLabel(resolved.object), range: objectRange(resolved.object), reason: resolved.stays, where, sheetId: sheet.id });
      const group = placed.get(resolved.object.drawing) ?? new Map();
      group.set(resolved.object, { where, sheetId: sheet.id, told: resolved.stays !== undefined });
      placed.set(resolved.object.drawing, group);
      for (const patch of patchesFor(resolved)) {
        const list = patches.get(resolved.object.drawing) ?? [];
        list.push({ patch, object: resolved.object });
        patches.set(resolved.object.drawing, list);
      }
    }
  }
  for (const [name, group] of placed) {
    const part = workbook.opaque?.parts.find((p) => p.name === name);
    const bytes = part === undefined ? undefined : workbook.opaqueParts.get(part.hash)?.bytes;
    const source = bytes === undefined ? undefined : partText(bytes);
    const list = patches.get(name) ?? [];
    // (an object is written whole or not at all: one whose spans are not the corners of its own anchor, or overlap those of another object, or a drawing that is not there, leaves it where the
    // file had it, both corners, and it is told; every object involved is, the one a span was pointed at too. What is left cannot overlap, so nothing more is skipped)
    const bad = source === undefined ? new Set(list.map((l) => l.object)) : objectsWithBadSpans(source, [...group.keys()]);
    // (and any object whose spans are not what the reader recorded for it, for the hash of this very part: what a peer's value names is never written over, whatever the text there is)
    for (const object of objectsOffTheRecord([...group].map(([o, at]) => ({ object: o, sheet: at.sheetId })), workbook.opaque?.drawingSpans, name, part?.hash)) bad.add(object);
    for (const object of bad) {
      const at = group.get(object) as { where: string; sheetId: string; told: boolean };
      if (at.told) continue;
      at.told = true;
      out.notes.push({ what: objectLabel(object), range: objectRange(object), reason: 'stays', where: at.where, sheetId: at.sheetId });
    }
    if (source === undefined) continue;
    const text = patchDrawing(source, list.filter((l) => !bad.has(l.object)).map((l) => l.patch)).text;
    if (text !== source) out.partTexts.set(name, text);
  }
  for (const entry of workbook.opaque?.partAnchors ?? []) {
    const part = workbook.opaque?.parts.find((p) => p.name === entry.name);
    const bytes = part === undefined ? undefined : workbook.opaqueParts.get(part.hash)?.bytes;
    const text = bytes === undefined ? undefined : partText(bytes);
    if (text === undefined) continue;
    const done = resolveRefs(text, entry.anchors, entry.sheet ?? '', env, { keepSize: entry.scope === 'table' || entry.scope === 'pivotTable' });
    if (done.text !== text) out.partTexts.set(entry.name, done.text);
    // (a text that is not a plain range is told once the sheet it is on has had rows or columns inserted or deleted; a part that is on no sheet, always)
    const gated = entry.sheet !== undefined && edited.get(entry.sheet) !== true;
    const sheetName = entry.sheet === undefined ? undefined : env.fileName(entry.sheet);
    for (const n of done.notes) {
      if (n.reason === 'notPlain' && gated) continue;
      out.notes.push({ what: entry.scope === 'chart' ? 'chart' : entry.scope === 'table' ? 'table' : entry.scope === 'pivotTable' ? 'pivot table' : 'pivot cache', range: n.range, reason: n.reason, where: sheetName === undefined ? `part ${short(entry.name)}` : `sheet "${short(sheetName)}", part ${short(entry.name)}`, ...(entry.sheet === undefined ? {} : { sheetId: entry.sheet }) });
    }
  }
  return out;
}

const REASONS: Record<KeptNote['reason'], string> = {
  deleted: 'the rows or columns the range covered were all deleted, so it stays where the file had it',
  sheet: 'the sheet it names was deleted, so it stays as the file had it',
  notPlain: 'it is a name, a formula or a 3-D or structured reference, not one plain range, so it stays as the file had it and does not follow inserted or deleted rows or columns',
  size: 'it would change size (a table or a pivot table does not grow or shrink here), so it stays where the file had it',
  dropped: 'its row or column was deleted, so it is not written',
  absent: 'the rows or columns the range covered are no longer in the sheet (none of them was deleted: two peers changed the same place at once, and the order of the lines kept one change), so it stays where the file had it',
  absentDropped: 'its row or column is no longer in the sheet (it was not deleted: two peers changed the same place at once, and the order of the lines kept one change), so it is not written',
  moved: 'the rows or columns it covered were all deleted, so it moved to the first row and column after them and kept its size (it is at the cells where it would have gone, and follows what is inserted there)',
  limit: 'its place would be past the last row (1,048,576) or the last column (XFD) of a sheet, which a file cannot hold, so it stays where the file had it',
  stays: 'its anchors are inside a drawing or a legacy drawing the editor does not read or cannot write again, and stay where the file had them',
};

/** The line for a note: the stable id first, then where, what and which range, and why. */
export function keptAnchorLine(note: KeptNoteAt): string {
  return `${KEPT_ANCHOR_ID}: ${note.where}, ${note.what}${note.range === '' ? '' : ` ${note.range.length > 64 ? `${note.range.slice(0, 63)}…` : note.range}`}: ${REASONS[note.reason]}.`;
}

/** What the editor keeps that does not follow the rows and columns of its sheet, for the import report: ranges that are not one plain range, and what is anchored inside drawings. */
export function unfollowedKept(workbook: WorkbookImpl): { count: number; where: string[] } {
  let count = 0;
  const where: string[] = [];
  const add = (name: string, n: number): void => {
    if (n > 0 && !where.includes(name)) where.push(name);
    count += n;
  };
  for (const sheet of workbook.sheets.values()) {
    const data = (sheet as SheetImpl).config.opaque;
    if (data === undefined) continue;
    add(`sheet "${short(sheet.name)}"`, data.fragments.reduce((n, f) => n + (f.anchors?.filter((a) => a.fixed !== undefined).length ?? 0) + (stayPut(f.element) ? 1 : 0), 0) + unmovedDrawing(sheet as SheetImpl));
  }
  for (const entry of workbook.opaque?.partAnchors ?? []) {
    const sheet = entry.sheet === undefined ? undefined : workbook.sheets.get(entry.sheet);
    add(sheet === undefined ? `part ${short(entry.name)}` : `sheet "${short(sheet.name)}"`, entry.anchors.filter((a) => a.fixed !== undefined).length);
  }
  return { count, where: where.slice(0, 5) };
}
