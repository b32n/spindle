// Content the editor keeps but neither edits nor draws (S15): drawings with charts, shapes and images, pivot tables, slicers, sparklines, tables, external
// links, custom XML, page setup, protection flags, page breaks, ignored errors... as the file had it, to be written back as it was. The bytes of the
// parts are held by hash in the workbook (`WorkbookImpl.opaqueParts`); what is here is the graph that names them (`WorkbookOpaqueData`) and the elements of
// each sheet (`SheetOpaqueData`). Everything that crosses a boundary (a file, a peer, a saved document) is rebuilt by the sanitizers below, never spread.
//
// What names rows and columns is anchored to them by stable ids, like a merged region, so an insert or a delete moves it with the rows: the manual page breaks
// and the ranges whose errors are ignored, and every plain range inside the kept text of a sheet (sparklines, x14 conditional formats and validations, protected
// ranges, custom views...) or of a kept part (a table's range, a pivot table's location and source, a chart's series): see `opaque-refs.ts`. What cannot follow (a
// range whose corner row or column was deleted, a name or a 3-D reference in place of a range) and what the editor does not move (the anchors inside a drawing that are
// not objects of the sheet; the objects move with their cells, see `objects.ts`) is kept where the file put it, and told when the file is written and in the editor (`PreservedContent`, `keptAnchorLines`).

import type { XlsxOpaqueBreak, XlsxOpaqueFragment, XlsxOpaqueIgnoredError, XlsxOpaquePart, XlsxOpaqueRel, XlsxOpaqueSheet } from '@b32nio/spindle-shared/export/xlsx';
import { isOpaqueHash, type OpaquePart } from '@b32nio/spindle-shared/opaque';
import { sanitizePlainRegion } from './filters';
import { isLineId } from './line-format';
import { anchorRefs, columnLetters, resolveRefs, sanitizeAnchors, type KeptAnchorNote, type OpaqueAnchorData, type RefAnchorEnv, type RefResolveEnv, type RefScope } from './opaque-refs';
import { objectItems, sanitizeRecordedDrawings, type RecordedDrawing, type SheetObject } from './objects';
import type { MergedRegion } from './types';

/** One manual page break: `id` is the id of the row (or column) the break is above (left of). */
export interface OpaqueBreakData {
  id: string;
  /** Where the break was in the file (0-based), for the report when its row or column is deleted. */
  at?: number;
  min?: number;
  max?: number;
  man?: true;
  pt?: true;
}

/** One `ignoredError`: ranges anchored by ids, and the checks switched off for them. */
export interface OpaqueIgnoredErrorData {
  regions: MergedRegion[];
  flags: string[];
  /** The ranges as the file had them (`A1:B2`), for the report when a corner row or column is deleted. */
  ranges?: string[];
}

/** An element kept as written, with the places in its text that hold plain ranges (`opaque-refs.ts`). */
export interface OpaqueFragmentData extends XlsxOpaqueFragment {
  anchors?: OpaqueAnchorData[];
}

/** What one sheet keeps. Absent from a sheet that keeps nothing. */
export interface SheetOpaqueData {
  /** The `sheetId` the file gave the sheet, when it is not the sheet's place and kept content names sheets by it (`XlsxOpaqueSheet.sheetId`). */
  sheetId?: number;
  fragments: OpaqueFragmentData[];
  /** How many times rows or columns were inserted or deleted on this sheet since the file was read (shared: a flat key of the sheet's meta, outside the content). */
  edits?: number;
  rels?: XlsxOpaqueRel[];
  rowBreaks?: OpaqueBreakData[];
  colBreaks?: OpaqueBreakData[];
  ignoredErrors?: OpaqueIgnoredErrorData[];
}

/** What the workbook keeps besides the bytes of its parts: the graph of parts (names, hashes, content types, relationships), its own elements and relationships. */
export interface WorkbookOpaqueData {
  parts: XlsxOpaquePart[];
  fragments: XlsxOpaqueFragment[];
  rels: XlsxOpaqueRel[];
  /** The places that hold plain ranges in the kept parts that have some (tables, pivot tables and caches, charts), by part name; `sheet` is the sheet a table or pivot table is on. */
  partAnchors?: OpaquePartAnchors[];
  /** What the reader recorded of the objects of each drawing when the file was read (`RecordedDrawing`): the only spans the export writes over. */
  drawingSpans?: RecordedDrawing[];
}

export interface OpaquePartAnchors {
  name: string;
  scope: RefScope;
  sheet?: string;
  anchors: OpaqueAnchorData[];
}

// ---- bounds (a peer or a saved document can hold anything: every count and size is bounded) ------------------------------------------------

/**
 * The caps on the bytes of the kept parts: one part, and all of them together (the import's defaults, `maxOpaquePartBytes` and `maxOpaqueTotalBytes`). Every kept byte is
 * in the shared document too, so what a file opened into a shared workbook can bring is bounded by them, and the parts of a room a peer wrote that are over them are not loaded.
 */
export const MAX_OPAQUE_PART_BYTES = 16 * 1024 * 1024;
export const MAX_OPAQUE_TOTAL_BYTES = 64 * 1024 * 1024;

/** What a file's kept parts that the shared document cannot carry left out (`capPartsForRoom`): how many, how many bytes, and the first few names. */
export interface PartsLeftOut {
  count: number;
  bytes: number;
  where: string[];
}

/** The caps a room has on kept parts: one part, all of them, and their number. A parameter of `capPartsForRoom` so that the logic is tested with small ones; the room's are the defaults. */
export interface RoomCaps {
  partBytes: number;
  totalBytes: number;
  parts: number;
}

/**
 * The kept parts that fit the shared document's caps, in the order they come (a part over `MAX_OPAQUE_PART_BYTES`, one that would take the total past `MAX_OPAQUE_TOTAL_BYTES`
 * or the count past `MAX_OPAQUE_PARTS` is left out) and what was left out. The caps are the room's, not the import's: an import limit a host raised above them does not make a peer
 * hold a part (every peer refuses what is over them), so the opener does not write it and says so. `names` are the names the parts have in the graph, by hash, for the report.
 */
export function capPartsForRoom(parts: readonly OpaquePart[], names: ReadonlyMap<string, string>, caps: RoomCaps = ROOM_CAPS): { carried: OpaquePart[]; left: PartsLeftOut } {
  const carried: OpaquePart[] = [];
  const left: PartsLeftOut = { count: 0, bytes: 0, where: [] };
  let total = 0;
  for (const part of parts) {
    const size = part.bytes.byteLength;
    if (size > caps.partBytes || total + size > caps.totalBytes || carried.length >= caps.parts) {
      left.count++;
      left.bytes += size;
      if (left.where.length < 5) left.where.push(names.get(part.hash) ?? part.hash.slice(0, 12));
      continue;
    }
    total += size;
    carried.push(part);
  }
  return { carried, left };
}

/** The most parts the graph holds (the import limit `maxOpaqueParts`), elements of a sheet, relationships of a part or element, and the longest text of an element, a name, a type. */
export const MAX_OPAQUE_PARTS = 10_000;
export const ROOM_CAPS: RoomCaps = { partBytes: MAX_OPAQUE_PART_BYTES, totalBytes: MAX_OPAQUE_TOTAL_BYTES, parts: MAX_OPAQUE_PARTS };
export const MAX_SHEET_FRAGMENTS = 64;
export const MAX_OPAQUE_RELS = 4096;
export const MAX_FRAGMENT_TEXT = 8 * 1024 * 1024;
const MAX_NAME = 260;
const MAX_TYPE = 512;
const MAX_TARGET = 4096;
const MAX_BREAKS = 4096;
const MAX_IGNORED = 65_536;
const MAX_REGIONS = 4096;
const MAX_FLAG = 32;
const MAX_FLAGS = 16;
const MAX_ELEMENT = 40;

/** A count of structural edits that is a whole number above zero and bounded, or `undefined`. */
export const editCount = (v: unknown): number | undefined => (typeof v === 'number' && Number.isInteger(v) && v > 0 && v < 1_000_000_000 ? v : undefined);

const str = (v: unknown, max: number): v is string => typeof v === 'string' && v.length > 0 && v.length <= max;
const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
const count = (v: unknown, max: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v < max;

function sanitizeRel(value: unknown): XlsxOpaqueRel | undefined {
  if (!isObject(value)) return undefined;
  const { id, type, target, external } = value;
  if (!str(id, 64) || !str(type, MAX_TYPE) || !str(target, MAX_TARGET)) return undefined;
  return { id: `\0${id}`.slice(1), type: `\0${type}`.slice(1), target: `\0${target}`.slice(1), ...(external === true ? { external: true as const } : {}) };
}

function sanitizeRels(value: unknown): XlsxOpaqueRel[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: XlsxOpaqueRel[] = [];
  for (const item of value.slice(0, MAX_OPAQUE_RELS)) {
    const rel = sanitizeRel(item);
    if (rel) out.push(rel);
  }
  return out.length > 0 ? out : undefined;
}

function sanitizeFragments(value: unknown, max: number): OpaqueFragmentData[] {
  if (!Array.isArray(value)) return [];
  const out: OpaqueFragmentData[] = [];
  for (const item of value.slice(0, max)) {
    if (!isObject(item) || !str(item.element, MAX_ELEMENT) || !str(item.xml, MAX_FRAGMENT_TEXT)) continue;
    const rels = sanitizeRels(item.rels);
    const anchors = sanitizeAnchors(item.anchors);
    out.push({ element: item.element, xml: item.xml, ...(rels ? { rels } : {}), ...(anchors ? { anchors } : {}) });
  }
  return out;
}

const PART_SCOPES: ReadonlySet<string> = new Set<RefScope>(['sheet', 'table', 'pivotTable', 'pivotCache', 'chart']);

function sanitizePartAnchors(value: unknown): OpaquePartAnchors[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: OpaquePartAnchors[] = [];
  for (const item of value.slice(0, MAX_OPAQUE_PARTS)) {
    if (!isObject(item) || !str(item.name, MAX_NAME) || typeof item.scope !== 'string' || !PART_SCOPES.has(item.scope)) continue;
    const anchors = sanitizeAnchors(item.anchors);
    if (!anchors) continue;
    out.push({ name: `\0${item.name}`.slice(1), scope: item.scope as RefScope, ...(isLineId(item.sheet) ? { sheet: `\0${item.sheet}`.slice(1) } : {}), anchors });
  }
  return out.length > 0 ? out : undefined;
}

/** The kept parts of a workbook, rebuilt from anything: only well-formed entries (names, 64-digit hashes, content types as text), at most `MAX_OPAQUE_PARTS`. `undefined` when nothing is left. */
export function sanitizeWorkbookOpaque(value: unknown): WorkbookOpaqueData | undefined {
  if (!isObject(value)) return undefined;
  const parts: XlsxOpaquePart[] = [];
  for (const item of Array.isArray(value.parts) ? value.parts.slice(0, MAX_OPAQUE_PARTS) : []) {
    if (!isObject(item) || !str(item.name, MAX_NAME) || !isOpaqueHash(item.hash) || !str(item.contentType, 255)) continue;
    const rels = sanitizeRels(item.rels);
    parts.push({ name: `\0${item.name}`.slice(1), hash: item.hash, contentType: `\0${item.contentType}`.slice(1), ...(rels ? { rels } : {}) });
  }
  const fragments = sanitizeFragments(value.fragments, MAX_SHEET_FRAGMENTS);
  const rels = sanitizeRels(value.rels) ?? [];
  const partAnchors = sanitizePartAnchors(value.partAnchors);
  const drawingSpans = sanitizeRecordedDrawings(value.drawingSpans);
  return parts.length > 0 || fragments.length > 0 || rels.length > 0 ? { parts, fragments, rels, ...(partAnchors ? { partAnchors } : {}), ...(drawingSpans ? { drawingSpans } : {}) } : undefined;
}

function sanitizeBreaks(value: unknown): OpaqueBreakData[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: OpaqueBreakData[] = [];
  for (const item of value.slice(0, MAX_BREAKS)) {
    if (!isObject(item) || !isLineId(item.id)) continue;
    const b: OpaqueBreakData = { id: `\0${item.id}`.slice(1) };
    if (count(item.at, 1_048_576)) b.at = item.at;
    if (count(item.min, 1_048_576)) b.min = item.min;
    if (count(item.max, 1_048_576)) b.max = item.max;
    if (item.man === true) b.man = true;
    if (item.pt === true) b.pt = true;
    out.push(b);
  }
  return out.length > 0 ? out : undefined;
}

function sanitizeIgnored(value: unknown): OpaqueIgnoredErrorData[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: OpaqueIgnoredErrorData[] = [];
  for (const item of value.slice(0, MAX_IGNORED)) {
    if (!isObject(item) || !Array.isArray(item.regions)) continue;
    const regions = item.regions.slice(0, MAX_REGIONS).flatMap((r) => sanitizePlainRegion(r) ?? []);
    if (regions.length === 0) continue;
    const flags = Array.isArray(item.flags) ? item.flags.filter((f): f is string => str(f, MAX_FLAG)).slice(0, MAX_FLAGS) : [];
    const ranges = Array.isArray(item.ranges) ? item.ranges.filter((r): r is string => str(r, 32)).slice(0, MAX_REGIONS) : [];
    out.push({ regions, flags, ...(ranges.length > 0 ? { ranges } : {}) });
  }
  return out.length > 0 ? out : undefined;
}

/** What a sheet keeps, rebuilt from anything (a peer's value, a saved document): `undefined` when nothing valid is left. */
export function sanitizeSheetOpaque(value: unknown): SheetOpaqueData | undefined {
  if (!isObject(value)) return undefined;
  const fragments = sanitizeFragments(value.fragments, MAX_SHEET_FRAGMENTS);
  const rels = sanitizeRels(value.rels);
  const rowBreaks = sanitizeBreaks(value.rowBreaks);
  const colBreaks = sanitizeBreaks(value.colBreaks);
  const ignoredErrors = sanitizeIgnored(value.ignoredErrors);
  const sheetId = typeof value.sheetId === 'number' && Number.isInteger(value.sheetId) && value.sheetId >= 1 && value.sheetId <= 65_000 ? value.sheetId : undefined;
  const edits = editCount(value.edits);
  if (fragments.length === 0 && !rels && !rowBreaks && !colBreaks && !ignoredErrors && sheetId === undefined) return undefined;
  return { ...(sheetId === undefined ? {} : { sheetId }), ...(edits === undefined ? {} : { edits }), fragments, ...(rels ? { rels } : {}), ...(rowBreaks ? { rowBreaks } : {}), ...(colBreaks ? { colBreaks } : {}), ...(ignoredErrors ? { ignoredErrors } : {}) };
}

// ---- ids and positions -----------------------------------------------------------------------------------------------------------------------

/** What anchoring needs of a sheet: the stable id of a row or column (made when the line has none yet) and where an id is now. */
export interface AnchorSheet {
  ensureRowId(row: number): string;
  ensureColId(col: number): string;
  getRowIndex(rowId: string): number | undefined;
  getColIndex(colId: string): number | undefined;
}

/** The elements of a sheet whose text can hold ranges (the others name no cell). */
const SCANNED_ELEMENTS: ReadonlySet<string> = new Set(['extLst', 'protectedRanges', 'customSheetViews', 'scenarios', 'cellWatches', 'dataConsolidate']);

/** What anchoring the ranges inside the text of a sheet's elements needs: the places that name sheets, and the sheet this one is. */
export interface SheetRefs {
  env: RefAnchorEnv;
  sheetId: string;
}

/** A sheet's kept elements as the reader found them, anchored to the rows and columns by id (and, with `refs`, the ranges inside their text). */
export function anchorSheetOpaque(sheet: AnchorSheet, raw: XlsxOpaqueSheet, refs?: SheetRefs): SheetOpaqueData {
  const breaks = (list: readonly XlsxOpaqueBreak[] | undefined, ensure: (n: number) => string): OpaqueBreakData[] | undefined =>
    list && list.length > 0 ? list.map(({ id, ...rest }) => ({ id: ensure(id), at: id, ...rest })) : undefined;
  const ignored: OpaqueIgnoredErrorData[] | undefined = raw.ignoredErrors?.map((e: XlsxOpaqueIgnoredError) => ({
    regions: e.ranges.map((r) => ({ startRowId: sheet.ensureRowId(r.startRow), startColId: sheet.ensureColId(r.startCol), endRowId: sheet.ensureRowId(r.endRow), endColId: sheet.ensureColId(r.endCol) })),
    flags: e.flags,
    ranges: e.ranges.map((r) => (r.startRow === r.endRow && r.startCol === r.endCol ? `${columnLetters(r.startCol)}${r.startRow + 1}` : `${columnLetters(r.startCol)}${r.startRow + 1}:${columnLetters(r.endCol)}${r.endRow + 1}`)).slice(0, MAX_REGIONS),
  }));
  const rowBreaks = breaks(raw.rowBreaks, (n) => sheet.ensureRowId(n));
  const colBreaks = breaks(raw.colBreaks, (n) => sheet.ensureColId(n));
  const fragments: OpaqueFragmentData[] = refs
    ? raw.fragments.map((f) => {
        if (!SCANNED_ELEMENTS.has(f.element)) return f;
        const anchors = anchorRefs(f.xml, 'sheet', refs.sheetId, refs.env);
        return anchors.length > 0 ? { ...f, anchors } : f;
      })
    : raw.fragments;
  return {
    ...(raw.sheetId === undefined ? {} : { sheetId: raw.sheetId }),
    fragments,
    ...(raw.rels && raw.rels.length > 0 ? { rels: raw.rels } : {}),
    ...(rowBreaks ? { rowBreaks } : {}),
    ...(colBreaks ? { colBreaks } : {}),
    ...(ignored && ignored.length > 0 ? { ignoredErrors: ignored } : {}),
  };
}

/** One thing of a sheet's or part's kept content that did not follow the rows and columns, or was left out, for the report. */
export interface KeptNote {
  /** What it is, as the editor says it (`extensions (sparklines, slicers, conditional formats)`, `page breaks`...). */
  what: string;
  /** The range as the file had it (empty for what has no range of its own, an anchor inside a drawing). */
  range: string;
  reason: KeptAnchorNote['reason'] | 'stays' | 'moved' | 'limit';
}

/** The elements whose own anchors sit inside a part the editor does not read: they stay where the file put them (the objects of a drawing are moved: `objects.ts`). */
const STAYS_PUT: ReadonlySet<string> = new Set(['legacyDrawing', 'controls', 'oleObjects', 'picture']);

/** Whether a kept sheet element holds anchors the editor does not move (the objects of a drawing are moved: `objects.ts`). */
export const stayPut = (element: string): boolean => STAYS_PUT.has(element);

/** A sheet's kept elements with the anchors at the positions they are at now (what the export writes), and what did not follow. An anchor whose row or column has been deleted is left out and told. */
export function resolveSheetOpaqueNoted(sheet: Pick<AnchorSheet, 'getRowIndex' | 'getColIndex'>, data: SheetOpaqueData, refs?: { env: RefResolveEnv; sheetId: string }): { sheet: XlsxOpaqueSheet; notes: KeptNote[] } {
  const notes: KeptNote[] = [];
  // (a page break is one line, not a range with corners to shrink: when its row or column is deleted the break goes with it, as in Excel, and it is told)
  const breaks = (list: readonly OpaqueBreakData[] | undefined, at: (id: string) => number | undefined, axis: string): XlsxOpaqueBreak[] | undefined => {
    const out: XlsxOpaqueBreak[] = [];
    for (const { id, at: was, ...rest } of list ?? []) {
      const index = at(id);
      if (index !== undefined) out.push({ id: index, ...rest });
      else notes.push({ what: 'page breaks', range: was === undefined ? '' : axis === 'row' ? `row ${was + 1}` : `column ${columnLetters(was)}`, reason: 'dropped' });
    }
    return out.length > 0 ? out : undefined;
  };
  const ignored: XlsxOpaqueIgnoredError[] = [];
  for (const e of data.ignoredErrors ?? []) {
    const ranges = e.regions.flatMap((r, i) => {
      const startRow = sheet.getRowIndex(r.startRowId);
      const endRow = sheet.getRowIndex(r.endRowId);
      const startCol = sheet.getColIndex(r.startColId);
      const endCol = sheet.getColIndex(r.endColId);
      if (startRow !== undefined && endRow !== undefined && startCol !== undefined && endCol !== undefined) {
        return [{ startRow: Math.min(startRow, endRow), endRow: Math.max(startRow, endRow), startCol: Math.min(startCol, endCol), endCol: Math.max(startCol, endCol) }];
      }
      // a corner whose line was deleted is the first of its heirs that stays, as for every other range (a range with nothing left of it is dropped: Excel removes it, and it is told)
      const [sr, er, sc, ec]: Array<number | undefined> = refs === undefined ? [] : [refs.env.rowIndex(refs.sheetId, r.startRowId, 'after'), refs.env.rowIndex(refs.sheetId, r.endRowId, 'before'), refs.env.colIndex(refs.sheetId, r.startColId, 'after'), refs.env.colIndex(refs.sheetId, r.endColId, 'before')];
      if (sr === undefined || er === undefined || sc === undefined || ec === undefined || sr > er || sc > ec) {
        notes.push({ what: 'ignored errors', range: e.ranges?.[i] ?? '', reason: 'dropped' });
        return [];
      }
      return [{ startRow: sr, endRow: er, startCol: sc, endCol: ec }];
    });
    if (ranges.length > 0) ignored.push({ ranges, flags: e.flags });
  }
  const rowBreaks = breaks(data.rowBreaks, (id) => sheet.getRowIndex(id), 'row');
  const colBreaks = breaks(data.colBreaks, (id) => sheet.getColIndex(id), 'column');
  const edited = (data.edits ?? 0) > 0;
  const fragments: XlsxOpaqueFragment[] = data.fragments.map(({ anchors, ...f }) => {
    const what = LABELS[f.element] ?? f.element;
    if (edited && STAYS_PUT.has(f.element)) notes.push({ what, range: '', reason: 'stays' });
    if (!refs || !anchors) return f;
    const done = resolveRefs(f.xml, anchors, refs.sheetId, refs.env);
    for (const n of done.notes) if (n.reason !== 'notPlain' || edited) notes.push({ what, ...n });
    return done.text === f.xml ? f : { ...f, xml: done.text };
  });
  const out: XlsxOpaqueSheet = { ...(data.sheetId === undefined ? {} : { sheetId: data.sheetId }), fragments, ...(data.rels ? { rels: data.rels } : {}), ...(rowBreaks ? { rowBreaks } : {}), ...(colBreaks ? { colBreaks } : {}), ...(ignored.length > 0 ? { ignoredErrors: ignored } : {}) };
  return { sheet: out, notes };
}

/** A sheet's kept elements with the anchors at the positions they are at now (what the export writes). */
export function resolveSheetOpaque(sheet: Pick<AnchorSheet, 'getRowIndex' | 'getColIndex'>, data: SheetOpaqueData, refs?: { env: RefResolveEnv; sheetId: string }): XlsxOpaqueSheet {
  return resolveSheetOpaqueNoted(sheet, data, refs).sheet;
}

// ---- what is kept, for the editor ------------------------------------------------------------------------------------------------------------

/** The names of what is kept, as the editor says them (`element` of a sheet fragment, or the kind of a relationship), by what a person would call it. */
const LABELS: Record<string, string> = {
  drawing: 'drawing (charts, shapes, images)',
  legacyDrawing: 'form controls',
  controls: 'form controls',
  oleObjects: 'embedded objects',
  tableParts: 'tables',
  extLst: 'extensions (sparklines, slicers, conditional formats)',
  pageSetup: 'page setup',
  pageSetUpPr: 'page setup',
  printOptions: 'page setup',
  pageMargins: 'page setup',
  headerFooter: 'headers and footers',
  sheetProtection: 'sheet protection',
  protectedRanges: 'sheet protection',
  customSheetViews: 'custom views',
  phoneticPr: 'phonetic settings',
  pivotTable: 'pivot tables',
  rowBreaks: 'page breaks',
  colBreaks: 'page breaks',
  ignoredErrors: 'ignored errors',
  workbookProtection: 'workbook protection',
  externalReferences: 'external links',
  pivotCaches: 'pivot caches',
  customXml: 'custom XML',
};

export interface PreservedItem {
  /** What it is, as a person would say it. */
  label: string;
  count: number;
}

export interface PreservedSheet {
  sheetId: string;
  name: string;
  items: PreservedItem[];
  /** Some of what the sheet keeps did not follow the rows and columns, or was left out (`told` says what). */
  keptInPlace: boolean;
  /** The lines the export tells about it (`xlsx.package.keptAnchor: ...`), the same text. */
  told: string[];
}

/** The most lines about content that did not follow the rows and columns that are told one by one, by the export (`onWarning`) and by the editor's indicator (the others are counted in one more). */
export const MAX_KEPT_WARNINGS = 20;

/** What a workbook keeps as written, for the editor's indicator: the workbook's own, and each sheet's. Empty lists when nothing is kept. */
export interface PreservedContent {
  workbook: PreservedItem[];
  sheets: PreservedSheet[];
  /** Parts kept (bytes), and their total size. */
  parts: number;
  bytes: number;
  /** The lines the export tells about kept content that is on no sheet of its own (a pivot cache, a chart) and did not follow the rows and columns. */
  told: string[];
}

/** Items from names, one per label, in the order first met. */
export function tally(names: Iterable<string>): PreservedItem[] {
  const counts = new Map<string, number>();
  for (const name of names) {
    const label = LABELS[name] ?? name;
    counts.set(label, (counts.get(label) ?? 0) + 1);
  }
  return [...counts].map(([label, n]) => ({ label, count: n }));
}

/** The labels of a sheet's kept content. With `objects` (the sheet's drawing objects, S16) the drawing is listed by what is in it, and the anchors that are not objects are told. */
export function sheetItems(data: SheetOpaqueData, objects?: { list: readonly SheetObject[]; rest?: number }): PreservedItem[] {
  const names = data.fragments.filter((f) => objects === undefined || f.element !== 'drawing').map((f) => f.element);
  for (const rel of data.rels ?? []) names.push(rel.type.slice(rel.type.lastIndexOf('/') + 1));
  if (data.rowBreaks) names.push('rowBreaks');
  if (data.colBreaks) names.push('colBreaks');
  if (data.ignoredErrors) names.push('ignoredErrors');
  const items = tally(names);
  if (objects !== undefined) {
    items.push(...objectItems(objects.list));
    if (objects.rest !== undefined && objects.rest > 0) items.push({ label: 'drawing objects that are kept as written, not drawn or moved', count: objects.rest });
  }
  return items;
}

/** The labels of the workbook's kept content. */
export function workbookItems(data: WorkbookOpaqueData): PreservedItem[] {
  const names = data.fragments.map((f) => f.element);
  for (const rel of data.rels) names.push(rel.type.slice(rel.type.lastIndexOf('/') + 1));
  return tally(names);
}
