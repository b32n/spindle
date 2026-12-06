// The objects of a sheet's kept drawing (S16): pictures, charts, shapes, text boxes and controls, each with an anchor in the stable ids of rows and columns (like a merged region or
// a kept range), so an insert, a delete, a resize or a hidden row moves them with their cells and every peer of a room puts them in the same place: where an anchor is now is read from the
// converged order maps (and, for a corner whose line was deleted, the heirs every peer has: `kept-heirs.ts`), never written. The drawing part itself stays as it came, byte for byte;
// when the file is written the text of its anchor corners is put together again where the cells are now (`patchDrawing`), and nothing else of it changes.
//
// What crosses a boundary (a file, a peer, a saved document) is rebuilt by `sanitizeSheetObject`, never spread; every count and size is bounded.

import type { XlsxObjectSpan, XlsxOpaqueObject } from '@b32nio/spindle-shared/export/xlsx';
import { isOpaqueHash } from '@b32nio/spindle-shared/opaque';
import { resolveLine, type KeptHeirs } from './kept-heirs';
import { isLineId } from './line-format';
import { columnLetters } from './opaque-refs';

export type SheetObjectKind = 'image' | 'chart' | 'shape' | 'textbox' | 'control' | 'other';

/** One corner of an anchor: the ids of its row and column, the offsets into the cell (EMU), and where it was in the file (0-based, for the report when its cells are deleted). */
export interface ObjectCorner {
  rowId: string;
  colId: string;
  rowOff: number;
  colOff: number;
  row: number;
  col: number;
}

export interface ObjectAnchor {
  type: 'oneCell' | 'twoCell' | 'absolute';
  from?: ObjectCorner;
  to?: ObjectCorner;
  editAs?: 'twoCell' | 'oneCell' | 'absolute';
  /** An absolute anchor's position (EMU from the top left of the sheet). */
  pos?: { x: number; y: number };
}

export type ImageWhy = 'format' | 'size' | 'count' | 'bytes' | 'missing';

export interface ObjectImage {
  format: string;
  width?: number;
  height?: number;
  /** Whether the picture is drawn (a placeholder shows otherwise, and `why` says why). */
  shown: boolean;
  why?: ImageWhy;
}

/** An object of a sheet's drawing, as the editor holds it. Not editable: moving, resizing and inserting are later work. */
export interface SheetObject {
  /** Unique on its sheet (the key it is shared under). */
  id: string;
  kind: SheetObjectKind;
  anchor: ObjectAnchor;
  /** The extent in EMU (914,400 to the inch, 9,525 to a pixel) when the file gives one. */
  size?: { cx: number; cy: number };
  name?: string;
  /** The alternative text the file gives. */
  alt?: string;
  /** The file hides the object (`hidden` on its properties): it is kept and written back, and not drawn. */
  hidden?: true;
  /** The kept parts the object shows or names (the picture's image, the chart), by name and hash. */
  partRefs: Array<{ name: string; hash: string }>;
  image?: ObjectImage;
  /** A picture's crop, each edge as a fraction of the image. */
  crop?: { l: number; t: number; r: number; b: number };
  /** The drawing part the anchor is written in, and the places in its text the corners are at. */
  drawing: string;
  spans: { from?: XlsxObjectSpan; to?: XlsxObjectSpan };
}

// ---- bounds ----------------------------------------------------------------------------------------------------------------------------------

/** Most objects one sheet holds, and the caps a room has on them (a flat key each in the shared document): over them, the rest of a drawing's anchors stay in it as kept content. */
export const MAX_SHEET_OBJECTS = 20_000;
export const MAX_ROOM_OBJECTS = 20_000;

const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;
const MAX_EMU = 2_147_483_647;
const MAX_NAME = 255;
const MAX_ALT = 2000;
const MAX_PART_NAME = 260;
const MAX_PARTS = 8;

const KINDS: ReadonlySet<string> = new Set(['image', 'chart', 'shape', 'textbox', 'control', 'other']);
const ANCHORS: ReadonlySet<string> = new Set(['oneCell', 'twoCell', 'absolute']);
const WHY: ReadonlySet<string> = new Set(['format', 'size', 'count', 'bytes', 'missing']);
const FORMATS: ReadonlySet<string> = new Set(['png', 'jpeg', 'gif', 'webp', 'bmp', 'svg', 'emf', 'wmf', 'tiff', 'unknown']);
const OBJECT_ID = /^[A-Za-z0-9_-]{1,32}$/;
// (the element of a corner of an anchor is `from` or `to`, with the prefix the file gives it: nothing else is ever written over, whatever a peer says its span is)
const TAG = /^(?:[A-Za-z_][A-Za-z0-9._-]{0,63}:)?(from|to)$/;
const localName = (tag: string): string | undefined => TAG.exec(tag)?.[1];

const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v);
const whole = (v: unknown, max: number): v is number => typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= max;
const text = (v: unknown, max: number): v is string => typeof v === 'string' && v.length > 0 && v.length <= max;
const own = (s: string): string => `\0${s}`.slice(1);

/** Whether `id` can be the id of an object (and so a key of the shared document): short, plain characters, and no name that is special on an object. */
export const isObjectId = (id: unknown): id is string => typeof id === 'string' && OBJECT_ID.test(id) && id !== '__proto__' && id !== 'constructor' && id !== 'prototype';

function sanitizeCorner(value: unknown): ObjectCorner | undefined {
  if (!isObject(value)) return undefined;
  const { rowId, colId, rowOff, colOff, row, col } = value;
  if (!isLineId(rowId) || !isLineId(colId) || !whole(rowOff, MAX_EMU) || !whole(colOff, MAX_EMU) || !whole(row, MAX_ROW) || !whole(col, MAX_COL)) return undefined;
  return { rowId: own(rowId), colId: own(colId), rowOff, colOff, row, col };
}

function sanitizeSpan(value: unknown, corner: 'from' | 'to'): XlsxObjectSpan | undefined {
  if (!isObject(value)) return undefined;
  const { start, end, tag } = value;
  if (!whole(start, MAX_EMU) || !whole(end, MAX_EMU) || end <= start || typeof tag !== 'string' || localName(tag) !== corner) return undefined;
  return { start, end, tag: own(tag) };
}

/** An object from anything a peer or a saved document holds: only a well-formed one (the anchor has what its kind needs), rebuilt field by field; `undefined` otherwise. */
export function sanitizeSheetObject(value: unknown): SheetObject | undefined {
  if (!isObject(value)) return undefined;
  const { id, kind, anchor, size, name, alt, partRefs, image, crop, drawing, spans } = value;
  if (!isObjectId(id) || typeof kind !== 'string' || !KINDS.has(kind) || !isObject(anchor) || typeof anchor.type !== 'string' || !ANCHORS.has(anchor.type) || !text(drawing, MAX_PART_NAME) || !isObject(spans)) return undefined;
  const type = anchor.type as ObjectAnchor['type'];
  const from = anchor.from === undefined ? undefined : sanitizeCorner(anchor.from);
  const to = anchor.to === undefined ? undefined : sanitizeCorner(anchor.to);
  const pos = isObject(anchor.pos) && whole(anchor.pos.x, MAX_EMU) && whole(anchor.pos.y, MAX_EMU) ? { x: anchor.pos.x, y: anchor.pos.y } : undefined;
  const sizeOk = isObject(size) && whole(size.cx, MAX_EMU) && whole(size.cy, MAX_EMU);
  // each kind of anchor has what it needs: a corner and an extent, two corners, a position and an extent
  if (type === 'oneCell' && (from === undefined || !sizeOk)) return undefined;
  if (type === 'twoCell' && (from === undefined || to === undefined)) return undefined;
  if (type === 'absolute' && (pos === undefined || !sizeOk)) return undefined;
  const refs: SheetObject['partRefs'] = [];
  for (const ref of Array.isArray(partRefs) ? partRefs.slice(0, MAX_PARTS) : []) {
    if (isObject(ref) && text(ref.name, MAX_PART_NAME) && isOpaqueHash(ref.hash)) refs.push({ name: own(ref.name), hash: ref.hash });
  }
  const out: SheetObject = { id: own(id), kind: kind as SheetObjectKind, anchor: { type }, partRefs: refs, drawing: own(drawing), spans: {} };
  if (from) {
    out.anchor.from = from;
    const span = sanitizeSpan(spans.from, 'from');
    if (span === undefined) return undefined;
    out.spans.from = span;
  }
  if (to) {
    out.anchor.to = to;
    const span = sanitizeSpan(spans.to, 'to');
    if (span === undefined) return undefined;
    out.spans.to = span;
  }
  if (pos && type === 'absolute') out.anchor.pos = pos;
  if (anchor.editAs === 'twoCell' || anchor.editAs === 'oneCell' || anchor.editAs === 'absolute') out.anchor.editAs = anchor.editAs;
  if (sizeOk) out.size = { cx: (size as { cx: number }).cx, cy: (size as { cy: number }).cy };
  if (text(name, MAX_NAME)) out.name = own(name);
  if (text(alt, MAX_ALT)) out.alt = own(alt);
  if (value.hidden === true) out.hidden = true;
  if (isObject(image) && typeof image.format === 'string' && FORMATS.has(image.format) && typeof image.shown === 'boolean') {
    const img: ObjectImage = { format: image.format, shown: image.shown };
    if (whole(image.width, MAX_EMU) && whole(image.height, MAX_EMU)) {
      img.width = image.width;
      img.height = image.height;
    }
    if (typeof image.why === 'string' && WHY.has(image.why)) img.why = image.why as ImageWhy;
    out.image = img;
  }
  if (isObject(crop)) {
    const edge = (v: unknown): number | undefined => (typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 1 ? v : undefined);
    const [l, t, r, b] = [edge(crop.l), edge(crop.t), edge(crop.r), edge(crop.b)];
    if (l !== undefined && t !== undefined && r !== undefined && b !== undefined && l + r < 1 && t + b < 1) out.crop = { l, t, r, b };
  }
  return out;
}

/** The objects of a sheet from a list (a saved document): each well-formed one, ids unique (the first wins), at most `MAX_SHEET_OBJECTS`; `undefined` when none is left. */
export function sanitizeSheetObjects(value: unknown): SheetObject[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: SheetObject[] = [];
  const seen = new Set<string>();
  for (const item of value) {
    if (out.length >= MAX_SHEET_OBJECTS) break;
    const object = sanitizeSheetObject(item);
    if (object === undefined || seen.has(object.id)) continue;
    seen.add(object.id);
    out.push(object);
  }
  return out.length > 0 ? out : undefined;
}

/** A count of anchors left in a drawing that is a whole number, zero or more, and bounded, or `undefined`. Zero is told: a drawing that was read and has nothing left over is not one nobody read. */
export const restCount = (v: unknown): number | undefined => (typeof v === 'number' && Number.isInteger(v) && v >= 0 && v < 1_000_000_000 ? v : undefined);

// ---- anchoring (a file) ----------------------------------------------------------------------------------------------------------------------

/** What anchoring needs of a sheet: the stable id of a row or column, made when the line has none yet. */
export interface ObjectLines {
  ensureRowId(row: number): string;
  ensureColId(col: number): string;
}

/** The objects a reader found, anchored to the rows and columns by id. `hashes` are the kept parts by name; a part that is not kept (a picture the budget left out) is not named. */
export function anchorObjects(sheet: ObjectLines, raw: readonly XlsxOpaqueObject[], hashes: ReadonlyMap<string, string>): SheetObject[] {
  const corner = (c: NonNullable<XlsxOpaqueObject['from']>): ObjectCorner => ({ rowId: sheet.ensureRowId(c.row), colId: sheet.ensureColId(c.col), rowOff: c.rowOff, colOff: c.colOff, row: c.row, col: c.col });
  return raw.map((o, i): SheetObject => {
    const partRefs = o.parts.flatMap((name) => {
      const hash = hashes.get(name);
      return hash === undefined ? [] : [{ name, hash }];
    });
    const object: SheetObject = {
      // (zero-padded, so the keys the objects are shared under sort in the order they are drawn)
      id: `o${String(i + 1).padStart(5, '0')}`,
      kind: o.kind,
      anchor: { type: o.anchor, ...(o.from ? { from: corner(o.from) } : {}), ...(o.to ? { to: corner(o.to) } : {}), ...(o.editAs ? { editAs: o.editAs } : {}), ...(o.pos ? { pos: o.pos } : {}) },
      partRefs,
      drawing: o.drawing,
      spans: o.spans,
    };
    if (o.size) object.size = o.size;
    if (o.name) object.name = o.name;
    if (o.alt) object.alt = o.alt;
    if (o.hidden) object.hidden = true;
    if (o.crop) object.crop = o.crop;
    if (o.image) {
      // (a picture whose part was not kept has nothing to draw)
      const missing = o.kind === 'image' && partRefs.length === 0 && o.image.shown;
      object.image = { ...o.image, format: o.image.format as ObjectImage['format'], ...(missing ? { shown: false, why: 'missing' as const } : {}) };
    }
    return object;
  });
}

// ---- where an object is now (read from the converged order maps) -----------------------------------------------------------------------------

/** What a resolver needs of a sheet: where a row or column id is now (`undefined` when the line is gone), and the heirs of the corners a delete took away. */
export interface ObjectPlaces {
  getRowIndex(rowId: string): number | undefined;
  getColIndex(colId: string): number | undefined;
  keptHeirs?: KeptHeirs;
}

export interface ResolvedCorner {
  row: number;
  col: number;
  rowOff: number;
  colOff: number;
}

/** Why an object is not where its cells moved it: all its rows or columns were deleted (`deleted`), or its lines are no longer in the sheet though none was deleted (`absent`, two peers changed the same place at once). It stays where the file had it. */
export type ObjectStay = 'deleted' | 'absent';

export interface ResolvedObject {
  object: SheetObject;
  from?: ResolvedCorner;
  to?: ResolvedCorner;
  stays?: ObjectStay;
}

/**
 * One corner now. A line that is in the order maps is where it is (the file's offset stays); one that was deleted is the first of its heirs that stays, a top or left corner (`after`) moving
 * down or right, a bottom or right one (`before`) up or left, and its offset into the cell is 0 (the cell is another one now). `undefined` when a line has nowhere to be.
 */
function resolveCorner(sheet: ObjectPlaces, c: ObjectCorner, toward: 'after' | 'before'): ResolvedCorner | undefined {
  const direct = { row: sheet.getRowIndex(c.rowId), col: sheet.getColIndex(c.colId) };
  const row = direct.row ?? resolveLine(sheet.keptHeirs, 'row', c.rowId, toward, (id) => sheet.getRowIndex(id));
  const col = direct.col ?? resolveLine(sheet.keptHeirs, 'col', c.colId, toward, (id) => sheet.getColIndex(id));
  if (row === undefined || col === undefined) return undefined;
  return { row, col, rowOff: direct.row === undefined ? 0 : c.rowOff, colOff: direct.col === undefined ? 0 : c.colOff };
}

/** The place the file had a corner at, for an object that stays. */
const fileCorner = (c: ObjectCorner): ResolvedCorner => ({ row: c.row, col: c.col, rowOff: c.rowOff, colOff: c.colOff });

/**
 * The bottom right corner of a two-cell anchor that does not resize (`editAs="oneCell"`): where `a` (the top left now) puts it when the anchor keeps the extent the file gave it, as many rows
 * and columns on and the file's offsets into the last cell. The extent is the file's own (the rows and columns between its corners), so it is the same on every peer.
 */
function keepExtent(a: ResolvedCorner, from: ObjectCorner, to: ObjectCorner): ResolvedCorner {
  return { row: Math.min(MAX_ROW, a.row + (to.row - from.row)), col: Math.min(MAX_COL, a.col + (to.col - from.col)), rowOff: to.rowOff, colOff: to.colOff };
}

/**
 * Where `object` is now: its corners at the rows and columns they are at (an absolute anchor has none and does not move), or where the file had it with the reason it stays.
 *
 * A two-cell anchor says what a change of the cells under it does to it, in `editAs` (ECMA-376 Part 1, ST_EditAs: `twoCell` is "move and size with cells", `oneCell` is "move with cells but
 * do not resize", `absolute` is "do not move or resize"; `twoCell` when the attribute is missing or not one of the three). So both corners follow their cells for `twoCell`; `oneCell` keeps the
 * top left corner with its cell and the extent the file gave (`keepExtent`: an insert or a delete inside the object does not make it taller or wider); `absolute` is where the file had it, whatever
 * is inserted or deleted (it stays by its own rule, not because anything was lost, so nothing is told). Not Excel-verified (D8).
 */
export function resolveObject(sheet: ObjectPlaces, object: SheetObject): ResolvedObject {
  const { from, to, editAs } = object.anchor;
  if (from === undefined) return { object };
  if (to !== undefined && editAs === 'absolute') return { object, from: fileCorner(from), to: fileCorner(to) };
  const a = resolveCorner(sheet, from, 'after');
  const b = to === undefined ? undefined : resolveCorner(sheet, to, 'before');
  // a corner with nowhere to be, or a range with nothing left between its corners (all its rows or all its columns were deleted): whatever the anchor does with its size, it stays
  const gone = a === undefined || (to !== undefined && (b === undefined || a.row > b.row || a.col > b.col));
  if (!gone) return { object, from: a, ...(b ? { to: editAs === 'oneCell' ? keepExtent(a, from, to as ObjectCorner) : b } : {}) };
  const unresolved = [from, ...(to ? [to] : [])].some((c) => sheet.keptHeirs?.has(`r:${c.rowId}`) === true || sheet.keptHeirs?.has(`c:${c.colId}`) === true);
  return { object, from: fileCorner(from), ...(to ? { to: fileCorner(to) } : {}), stays: unresolved ? 'deleted' : 'absent' };
}

/** Every object of a sheet where it is now. */
export const resolveObjects = (sheet: ObjectPlaces, objects: readonly SheetObject[]): ResolvedObject[] => objects.map((o) => resolveObject(sheet, o));

// ---- a sort exchanged the ids of rows ----------------------------------------------------------------------------------------------------------

/** `objects` with the row ids of their corners replaced by `rows` (a sort moves the ids of the rows it sorts, and an object is a place on the sheet, not the rows that happen to be there). The same array when nothing changed. */
export function moveObjectRowIds(objects: readonly SheetObject[], rows: ReadonlyMap<string, string>): readonly SheetObject[] {
  let changed = false;
  const next = objects.map((o) => {
    const { from, to } = o.anchor;
    const f = from === undefined ? undefined : rows.get(from.rowId);
    const t = to === undefined ? undefined : rows.get(to.rowId);
    if (f === undefined && t === undefined) return o;
    changed = true;
    return { ...o, anchor: { ...o.anchor, ...(f === undefined || from === undefined ? {} : { from: { ...from, rowId: f } }), ...(t === undefined || to === undefined ? {} : { to: { ...to, rowId: t } }) } };
  });
  return changed ? next : objects;
}

// ---- writing the anchors again ---------------------------------------------------------------------------------------------------------------

const sameCorner = (c: ObjectCorner, r: ResolvedCorner): boolean => c.row === r.row && c.col === r.col && c.rowOff === r.rowOff && c.colOff === r.colOff;

/** The element of an anchor corner with its four children, in the prefix of the tag it replaces (`xdr:from` gives `xdr:col`...). */
function cornerXml(tag: string, c: ResolvedCorner): string {
  const p = tag.includes(':') ? tag.slice(0, tag.indexOf(':') + 1) : '';
  return `<${tag}><${p}col>${c.col}</${p}col><${p}colOff>${c.colOff}</${p}colOff><${p}row>${c.row}</${p}row><${p}rowOff>${c.rowOff}</${p}rowOff></${tag}>`;
}

/** What replaces a span of a drawing's text. */
export interface DrawingPatch {
  span: XlsxObjectSpan;
  xml: string;
}

/** The patches that put an object's corners where its cells are now: none for one that has not moved (the text is written as it was), and none for one that stays. */
export function patchesFor(resolved: ResolvedObject): DrawingPatch[] {
  const { object, from, to, stays } = resolved;
  if (stays !== undefined) return [];
  const out: DrawingPatch[] = [];
  const pairs: Array<[ObjectCorner | undefined, ResolvedCorner | undefined, XlsxObjectSpan | undefined]> = [
    [object.anchor.from, from, object.spans.from],
    [object.anchor.to, to, object.spans.to],
  ];
  for (const [was, now, span] of pairs) {
    if (was !== undefined && now !== undefined && span !== undefined && !sameCorner(was, now)) out.push({ span, xml: cornerXml(span.tag, now) });
  }
  return out;
}

/** Whether `text` at `span` is the whole element the span names (its start tag, and its end tag at the end): a text a patch is not written into when it is not, and never one that is not a corner (`from` or `to`: a span a peer pointed at a shape or an anchor is not written over). */
const spanHolds = (source: string, span: XlsxObjectSpan): boolean => localName(span.tag) !== undefined && span.end <= source.length && source.startsWith(`<${span.tag}>`, span.start) && source.endsWith(`</${span.tag}>`, span.end);

/** Whether the spans of an object's anchor corners are the elements they name in `source` (the drawing's text as the editor reads it): an object whose are not cannot be written again, and is not modelled. */
export function objectSpansHold(source: string, object: Pick<XlsxOpaqueObject, 'from' | 'to' | 'spans'>): boolean {
  return (object.from === undefined || (object.spans.from !== undefined && spanHolds(source, object.spans.from))) && (object.to === undefined || (object.spans.to !== undefined && spanHolds(source, object.spans.to)));
}

/**
 * `source` (a drawing's text) with `patches` written in place of the spans they name. A patch whose span is not the element it names in this text (a text that is not the
 * one the span was read from) or that overlaps another is not written and is returned in `skipped`. The text outside the spans is untouched.
 */
export function patchDrawing(source: string, patches: readonly DrawingPatch[]): { text: string; skipped: DrawingPatch[] } {
  const skipped: DrawingPatch[] = [];
  const usable = patches.filter((p) => (spanHolds(source, p.span) ? true : (skipped.push(p), false))).sort((a, b) => a.span.start - b.span.start);
  const parts: string[] = [];
  let at = 0;
  for (const patch of usable) {
    if (patch.span.start < at) {
      skipped.push(patch);
      continue;
    }
    parts.push(source.slice(at, patch.span.start), patch.xml);
    at = patch.span.end;
  }
  parts.push(source.slice(at));
  return { text: parts.join(''), skipped };
}

// ---- the report ------------------------------------------------------------------------------------------------------------------------------

const KIND_LABEL: Readonly<Record<SheetObjectKind, string>> = { image: 'picture', chart: 'chart', shape: 'shape', textbox: 'text box', control: 'control', other: 'object' };
const KIND_PLURAL: Readonly<Record<SheetObjectKind, string>> = { image: 'pictures', chart: 'charts', shape: 'shapes', textbox: 'text boxes', control: 'controls', other: 'objects' };

/** What an object is called in a line of the report (`picture "Logo"`). */
export function objectLabel(object: SheetObject): string {
  const name = object.name === undefined ? '' : ` "${object.name.length > 40 ? `${object.name.slice(0, 39)}…` : object.name}"`;
  return `${KIND_LABEL[object.kind]}${name}`;
}

/** The cells an object had in the file (`B3:D8`, `B3`), for the report of one that stays. */
export function objectRange(object: SheetObject): string {
  const cell = (c: ObjectCorner): string => `${columnLetters(c.col)}${c.row + 1}`;
  const { from, to } = object.anchor;
  if (from === undefined) return '';
  return to === undefined ? cell(from) : `${cell(from)}:${cell(to)}`;
}

/** The label of what a sheet's objects are, counted by the kind a person would name, for the editor's list of what is kept. */
export function objectItems(objects: readonly SheetObject[]): Array<{ label: string; count: number }> {
  const counts = new Map<string, number>();
  for (const o of objects) {
    const label = o.kind === 'image' ? (o.image?.shown === true ? 'pictures (shown, not editable)' : 'pictures (kept, not drawn)') : `${KIND_PLURAL[o.kind]} (kept, not editable)`;
    counts.set(label, (counts.get(label) ?? 0) + 1);
  }
  return [...counts].map(([label, count]) => ({ label, count }));
}

// ---- the caps of a room ----------------------------------------------------------------------------------------------------------------------

/** What a file's objects that the shared document cannot carry left out: how many, and the first few sheets. */
export interface ObjectsLeftOut {
  count: number;
  where: string[];
}

/** One sheet's objects, for `capObjectsForRoom`. */
export interface SheetObjectsCap {
  name: string;
  objects: readonly SheetObject[] | undefined;
  rest: number | undefined;
}

/**
 * The objects that fit a room's cap over all the sheets, in the order they come (the first `max` of the workbook): what is over it is left out of the object list and counted in the
 * sheet's `rest`, so the anchor stays in the drawing as kept content (the drawing itself is in the shared document whole). Returns each sheet's new list and rest, and what was left out.
 */
export function capObjectsForRoom(sheets: readonly SheetObjectsCap[], max: number = MAX_ROOM_OBJECTS): { sheets: Array<{ objects: SheetObject[] | undefined; rest: number | undefined }>; left: ObjectsLeftOut } {
  let room = max;
  const left: ObjectsLeftOut = { count: 0, where: [] };
  const out = sheets.map((s) => {
    const list = s.objects ?? [];
    const kept = list.slice(0, Math.max(0, room));
    room -= kept.length;
    const over = list.length - kept.length;
    if (over > 0) {
      left.count += over;
      if (left.where.length < 5) left.where.push(s.name);
    }
    return { objects: kept.length > 0 ? [...kept] : undefined, rest: over > 0 ? (s.rest ?? 0) + over : s.rest };
  });
  return { sheets: out, left };
}
