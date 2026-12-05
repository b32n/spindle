// Content the editor keeps but neither edits nor draws (S15): drawings with charts, shapes and images, pivot tables, slicers, sparklines, tables, external
// links, custom XML, page setup, protection flags, page breaks, ignored errors... as the file had it, to be written back as it was. The bytes of the
// parts are held by hash in the workbook (`WorkbookImpl.opaqueParts`); what is here is the graph that names them (`WorkbookOpaqueData`) and the elements of
// each sheet (`SheetOpaqueData`). Everything that crosses a boundary (a file, a peer, a saved document) is rebuilt by the sanitizers below, never spread.
//
// Two kinds of sheet element are anchored to rows and columns by stable ids, like a merged region, so an insert or a delete moves them with the
// rows: the manual page breaks and the ranges whose errors are ignored. The other elements name cells inside their own text (a table's range, a sparkline's
// data, a drawing's anchor): they stay where the file put them, and the editor says so when rows or columns are inserted or deleted (`PreservedContent.keptInPlace`).

import type { XlsxOpaqueBreak, XlsxOpaqueFragment, XlsxOpaqueIgnoredError, XlsxOpaquePart, XlsxOpaqueRel, XlsxOpaqueSheet } from '@b32nio/spindle-shared/export/xlsx';
import { isOpaqueHash } from '@b32nio/spindle-shared/opaque';
import { sanitizePlainRegion } from './filters';
import { isLineId } from './line-format';
import type { MergedRegion } from './types';

/** One manual page break: `id` is the id of the row (or column) the break is above (left of). */
export interface OpaqueBreakData {
  id: string;
  min?: number;
  max?: number;
  man?: true;
  pt?: true;
}

/** One `ignoredError`: ranges anchored by ids, and the checks switched off for them. */
export interface OpaqueIgnoredErrorData {
  regions: MergedRegion[];
  flags: string[];
}

/** What one sheet keeps. Absent from a sheet that keeps nothing. */
export interface SheetOpaqueData {
  /** The `sheetId` the file gave the sheet, when it is not the sheet's place and kept content names sheets by it (`XlsxOpaqueSheet.sheetId`). */
  sheetId?: number;
  fragments: XlsxOpaqueFragment[];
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
}

// ---- bounds (a peer or a saved document can hold anything: every count and size is bounded) ------------------------------------------------

/**
 * The caps on the bytes of the kept parts: one part, and all of them together (the import's defaults, `maxOpaquePartBytes` and `maxOpaqueTotalBytes`). Every kept byte is
 * in the shared document too, so what a file opened into a shared workbook can bring is bounded by them, and the parts of a room a peer wrote that are over them are not loaded.
 */
export const MAX_OPAQUE_PART_BYTES = 16 * 1024 * 1024;
export const MAX_OPAQUE_TOTAL_BYTES = 64 * 1024 * 1024;

/** The most parts the graph holds (the import limit `maxOpaqueParts`), elements of a sheet, relationships of a part or element, and the longest text of an element, a name, a type. */
export const MAX_OPAQUE_PARTS = 10_000;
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

function sanitizeFragments(value: unknown, max: number): XlsxOpaqueFragment[] {
  if (!Array.isArray(value)) return [];
  const out: XlsxOpaqueFragment[] = [];
  for (const item of value.slice(0, max)) {
    if (!isObject(item) || !str(item.element, MAX_ELEMENT) || !str(item.xml, MAX_FRAGMENT_TEXT)) continue;
    const rels = sanitizeRels(item.rels);
    out.push({ element: item.element, xml: item.xml, ...(rels ? { rels } : {}) });
  }
  return out;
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
  return parts.length > 0 || fragments.length > 0 || rels.length > 0 ? { parts, fragments, rels } : undefined;
}

function sanitizeBreaks(value: unknown): OpaqueBreakData[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: OpaqueBreakData[] = [];
  for (const item of value.slice(0, MAX_BREAKS)) {
    if (!isObject(item) || !isLineId(item.id)) continue;
    const b: OpaqueBreakData = { id: `\0${item.id}`.slice(1) };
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
    out.push({ regions, flags });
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
  if (fragments.length === 0 && !rels && !rowBreaks && !colBreaks && !ignoredErrors && sheetId === undefined) return undefined;
  return { ...(sheetId === undefined ? {} : { sheetId }), fragments, ...(rels ? { rels } : {}), ...(rowBreaks ? { rowBreaks } : {}), ...(colBreaks ? { colBreaks } : {}), ...(ignoredErrors ? { ignoredErrors } : {}) };
}

// ---- ids and positions -----------------------------------------------------------------------------------------------------------------------

/** What anchoring needs of a sheet: the stable id of a row or column (made when the line has none yet) and where an id is now. */
export interface AnchorSheet {
  ensureRowId(row: number): string;
  ensureColId(col: number): string;
  getRowIndex(rowId: string): number | undefined;
  getColIndex(colId: string): number | undefined;
}

/** A sheet's kept elements as the reader found them, anchored to the rows and columns by id. */
export function anchorSheetOpaque(sheet: AnchorSheet, raw: XlsxOpaqueSheet): SheetOpaqueData {
  const breaks = (list: readonly XlsxOpaqueBreak[] | undefined, ensure: (n: number) => string): OpaqueBreakData[] | undefined =>
    list && list.length > 0 ? list.map(({ id, ...rest }) => ({ id: ensure(id), ...rest })) : undefined;
  const ignored: OpaqueIgnoredErrorData[] | undefined = raw.ignoredErrors?.map((e: XlsxOpaqueIgnoredError) => ({
    regions: e.ranges.map((r) => ({ startRowId: sheet.ensureRowId(r.startRow), startColId: sheet.ensureColId(r.startCol), endRowId: sheet.ensureRowId(r.endRow), endColId: sheet.ensureColId(r.endCol) })),
    flags: e.flags,
  }));
  const rowBreaks = breaks(raw.rowBreaks, (n) => sheet.ensureRowId(n));
  const colBreaks = breaks(raw.colBreaks, (n) => sheet.ensureColId(n));
  return {
    ...(raw.sheetId === undefined ? {} : { sheetId: raw.sheetId }),
    fragments: raw.fragments,
    ...(raw.rels && raw.rels.length > 0 ? { rels: raw.rels } : {}),
    ...(rowBreaks ? { rowBreaks } : {}),
    ...(colBreaks ? { colBreaks } : {}),
    ...(ignored && ignored.length > 0 ? { ignoredErrors: ignored } : {}),
  };
}

/** A sheet's kept elements with the anchors at the positions they are at now (what the export writes). An anchor whose row or column has been deleted is left out. */
export function resolveSheetOpaque(sheet: Pick<AnchorSheet, 'getRowIndex' | 'getColIndex'>, data: SheetOpaqueData): XlsxOpaqueSheet {
  const breaks = (list: readonly OpaqueBreakData[] | undefined, at: (id: string) => number | undefined): XlsxOpaqueBreak[] | undefined => {
    const out: XlsxOpaqueBreak[] = [];
    for (const { id, ...rest } of list ?? []) {
      const index = at(id);
      if (index !== undefined) out.push({ id: index, ...rest });
    }
    return out.length > 0 ? out : undefined;
  };
  const ignored: XlsxOpaqueIgnoredError[] = [];
  for (const e of data.ignoredErrors ?? []) {
    const ranges = e.regions.flatMap((r) => {
      const startRow = sheet.getRowIndex(r.startRowId);
      const endRow = sheet.getRowIndex(r.endRowId);
      const startCol = sheet.getColIndex(r.startColId);
      const endCol = sheet.getColIndex(r.endColId);
      return startRow === undefined || endRow === undefined || startCol === undefined || endCol === undefined ? [] : [{ startRow: Math.min(startRow, endRow), endRow: Math.max(startRow, endRow), startCol: Math.min(startCol, endCol), endCol: Math.max(startCol, endCol) }];
    });
    if (ranges.length > 0) ignored.push({ ranges, flags: e.flags });
  }
  const rowBreaks = breaks(data.rowBreaks, (id) => sheet.getRowIndex(id));
  const colBreaks = breaks(data.colBreaks, (id) => sheet.getColIndex(id));
  return { ...(data.sheetId === undefined ? {} : { sheetId: data.sheetId }), fragments: data.fragments, ...(data.rels ? { rels: data.rels } : {}), ...(rowBreaks ? { rowBreaks } : {}), ...(colBreaks ? { colBreaks } : {}), ...(ignored.length > 0 ? { ignoredErrors: ignored } : {}) };
}

// ---- what is kept, for the editor ------------------------------------------------------------------------------------------------------------

/** Sheet elements whose cells (or drawing anchors) are named inside their own text: they stay where the file put them when rows or columns are inserted or deleted. */
const ANCHORED_ELEMENTS: ReadonlySet<string> = new Set([
  'drawing', 'legacyDrawing', 'controls', 'oleObjects', 'tableParts', 'extLst', 'protectedRanges', 'customSheetViews', 'scenarios', 'cellWatches', 'dataConsolidate', 'picture',
]);

/** Whether a sheet keeps anything whose anchor does not move with the rows and columns (a pivot table, which is only a relationship, counts). */
export function hasUnanchoredOpaque(data: SheetOpaqueData | undefined): boolean {
  return data !== undefined && (data.fragments.some((f) => ANCHORED_ELEMENTS.has(f.element)) || (data.rels?.length ?? 0) > 0);
}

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
  /** Rows or columns were inserted or deleted on this sheet and it keeps something that does not move with them. */
  keptInPlace: boolean;
}

/** What a workbook keeps as written, for the editor's indicator: the workbook's own, and each sheet's. Empty lists when nothing is kept. */
export interface PreservedContent {
  workbook: PreservedItem[];
  sheets: PreservedSheet[];
  /** Parts kept (bytes), and their total size. */
  parts: number;
  bytes: number;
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

/** The labels of a sheet's kept content. */
export function sheetItems(data: SheetOpaqueData): PreservedItem[] {
  const names = data.fragments.map((f) => f.element);
  for (const rel of data.rels ?? []) names.push(rel.type.slice(rel.type.lastIndexOf('/') + 1));
  if (data.rowBreaks) names.push('rowBreaks');
  if (data.colBreaks) names.push('colBreaks');
  if (data.ignoredErrors) names.push('ignoredErrors');
  return tally(names);
}

/** The labels of the workbook's kept content. */
export function workbookItems(data: WorkbookOpaqueData): PreservedItem[] {
  const names = data.fragments.map((f) => f.element);
  for (const rel of data.rels) names.push(rel.type.slice(rel.type.lastIndexOf('/') + 1));
  return tally(names);
}
