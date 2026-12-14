// Y.Doc schema for collaborative workbooks.
//
// Layout:
//   meta:       Y.Map  — workbook-level fields (id, name, activeSheetId, defaults) and, from schema 4, the flat keys `date1904`
//                        (boolean) and `calcSettings` (CalcSettings JSON)
//   stylePool:  Y.Map  — styleId  → CellStyle JSON
//   formatPool: Y.Map  — formatId → CellFormat JSON
//   opaqueParts: Y.Map  — hash → `encodeOpaqueEntry` of a part kept byte for byte (schema 7); content-addressed, only ever added,
//                        outside the undo scope; meta also carries the flat key `opaque` (the graph of kept parts and the workbook's own kept elements)
//   sheetIds:   Y.Array<string>  — sheet display order
//   sheets:     Y.Map  — sheetId → per-sheet Y.Map (see SheetYTypes below)
//
// meta.schemaVersion is the version of this layout the room was written with (missing = 1, the layout described
// here). attachCollabToWorkbook refuses a room whose version is newer than COLLAB_SCHEMA_VERSION (see
// assertSchemaVersion), so an older client never re-saves a room and drops keys it does not know.
//
// Each sheet's Y.Map contains:
//   meta:       Y.Map  — id, name, rowCount, colCount, frozenRows/Cols, showGridLines, sortOrder JSON, and (schema 3) the default
//                        format of a column / row as flat keys `colFormat:<colId>` / `rowFormat:<rowId>` -> LineFormat, and
//                        (schema 4) `visibility`, `tabColor`, `zoom`, `rtl`
//   rowOrder:   Y.Array<rowId>
//   colOrder:   Y.Array<colId>
//   cells:      Y.Map<"rowId:colId", Cell JSON>
//   rowHeights: Y.Map<rowId, number>
//   colWidths:  Y.Map<colId, number>
//   hiddenRows: Y.Map<rowId, true>   — used as a set
//   hiddenCols: Y.Map<colId, true>
//   filters:    Y.Map<colId, ColumnFilter JSON>
//
// Cells are stored as plain JSON inside the Y.Map. Concurrent writes to
// DIFFERENT cells merge cleanly via Y.Map; same-cell concurrent writes are
// last-writer-wins, which is acceptable for v1. Going finer-grained (per
// cell-field Y.Map) is a future option.

import * as Y from 'yjs';
import { isLineId, sanitizeLineFormat } from '../line-format';
import { filterToJson, sanitizeColumnFilter, sanitizePlainRegion, sanitizeRegion, sanitizeSortExtra } from '../filters';
import { MAX_DEFINED_NAMES } from '@b32nio/spindle-shared';
import { nameKey, sanitizeNameData } from '../defined-names';
import type { DefinedNameData } from '../defined-names';
import {
  sanitizeCalcSettings,
  sanitizeColCount,
  sanitizeFrozen,
  sanitizeRowCount,
  sanitizeSize,
  sanitizeSortOrder,
  sanitizeTabColor,
  sanitizeVisibility,
  sanitizeZoom,
} from '../sheet-properties';
import type {
  Cell,
  CellFormat,
  CellStyle,
  ColumnFilter,
  LineFormat,
  MergedRegion,
  Selection,
  SheetData,
  WorkbookData,
} from '../types';
import type { SheetCommentThread } from '../comments';
import { encodeOpaqueEntry } from '@b32nio/spindle-shared/opaque';
import { MAX_HEIR_ENTRIES, sanitizeLineHeirs, type KeptHeirs, type LineHeirs } from '../kept-heirs';
import { editCount, sanitizeSheetOpaque, sanitizeWorkbookOpaque, type SheetOpaqueData } from '../opaque';
import { MAX_SHEET_OBJECTS, capObjectsForRoom, restCount, sanitizeSheetObject, type SheetObject } from '../objects';
import { MAX_CF_RANGES_SHEET, MAX_CF_RULES_PER_SHEET, capCfForRoom, sanitizeCfRule, type CfRule } from '../conditional-format';
import { MAX_DV_RANGES_SHEET, MAX_DV_RULES_PER_SHEET, capDvForRoom, sanitizeDvRule, sanitizeDvSettings, type DvRule, type DvSettings } from '../data-validation';

/**
 * The Y layout version this client reads and writes. 1 is the layout described above (rooms written before the key
 * existed have no `schemaVersion` and read as 1). Raised by any later change an older client could not read.
 *
 * 2: S4 formula interchange. A cell's JSON may carry `cachedOnly: true` (an imported formula the engine cannot evaluate:
 * `formula` is the file's text and `value` the result the file saved, never recalculated) and `arraySpan`
 * (`{ rows, cols, spill? }`, the extent of an array formula; `spill: true` for a dynamic-array one). A v1 client would recalculate such a cell to `#NAME?` or
 * re-evaluate its text without the mark, and on its next write of the cell keep or drop the keys unseen, so it must not join
 * a v2 room.
 *
 * 3: S6 styles. A sheet's `meta` Y.Map may carry flat keys `colFormat:<colId>` and `rowFormat:<rowId>` (`{ styleId?, formatId? }`, the default
 * format of a column or row: a cell typed there starts with it), and a style in the pool may carry the fields `underlineKind`,
 * `strikethrough`, `indent`, `shrinkToFit`, `fillPattern`, `patternColor` and `border*Kind`. A v2 client would not see the column
 * and row formats (it only sets individual `meta` keys, so it does not drop them either) and has no code for the new style fields, so
 * it would show the room differently from its peers and must not join a room holding them: a v3 client raises
 * `meta.schemaVersion` to 3 (`stampSchemaVersion`) when it attaches to a room and before its first v3 write. The keys live in a map every
 * sheet already has, so two peers writing the first formats of a room written before schema 3 at the same time both keep theirs
 * (no nested map is created lazily: two peers creating the same nested map keep only one of the two).
 *
 * 4: S7 sheet and workbook properties. A sheet's `meta` may carry the flat keys `visibility` (`hidden` | `veryHidden`; absent is visible),
 * `tabColor` (`#rrggbb`), `zoom` (10 to 400) and `rtl` (true), and the workbook's `meta` the flat keys `date1904` (true: the 1904 date system)
 * and `calcSettings` (the `calcPr` fields). A v3 client would show a hidden sheet as a tab, would evaluate the dates of a 1904 workbook
 * in the wrong system and, on the next export from that client, write the workbook back without them, so it must not join a room holding
 * them: a v4 client stamps the version when it attaches and before its first write of one of these keys. All are flat keys in maps every room
 * already has (no lazily created nested map), so two peers writing the first of them at the same time both keep theirs.
 *
 * 5: S8 defined names. The workbook has a top-level `names` Y.Map (like `threads`: every peer has the type, none creates it lazily) with the
 * flat keys `w:<NAME>` (workbook scope) and `s:<sheetId>:<NAME>` (local to a sheet), `<NAME>` the name in upper case, and as values
 * `{ name, scope?, refersTo, hidden?, comment? }`: `refersTo` is the text of the definition, parsed again by each peer that loads it. A v4
 * client does not read the map: it would evaluate a formula that uses a name to `#NAME?`, write the cell back with that result, and export the
 * workbook without its names, so it must not join a room that holds them: a v5 client stamps the version when it attaches and in the same
 * transaction as its first write of a name. Each peer's own entry is one key, so two peers adding different names at once keep both.
 *
 * 6: S10 filters and links. A cell's JSON may carry `hyperlink` as an object (`{ url, tooltip? }` or `{ location, tooltip? }`: an internal link, or one
 * with a tooltip) where schema 5 only has a string; a sheet's `meta` may carry the flat keys `autoFilter` and `sortRegion` (`{ startRowId, startColId,
 * endRowId, endColId, incomplete? }`: the range of the filter, header row first, and the range the sort order was applied to); and a value of the
 * sheet's `filters` map may be `{ type: 'custom', values: [...] }` (a multi-select: the values are an array, a Set does not survive the shared
 * document's encoding) or `{ type: 'extra', spec }` (criteria the file has and the editor keeps without evaluating). A v5 client would call
 * `.has` on the array of a multi-select while painting and stop, would show an internal link as nothing and, on its next write of the cell,
 * drop the object, so it must not join a room holding them: a v6 client stamps the version when it attaches and in the same transaction as its
 * first write of one of these. All are flat keys or values in maps every room already has, so two peers writing the first of them at the same time
 * both keep theirs. Each value read from a peer is rebuilt by `sanitizeHyperlink`, `sanitizeRegion` and `sanitizeColumnFilter` (nothing is spread).
 *
 * 7: S15 opaque content. The workbook has a top-level `opaqueParts` Y.Map (every peer has the type, none creates it lazily) from hash to the encoded part
 * (`encodeOpaqueEntry`: content type and bytes), only ever added to and outside the undo scope; the workbook's `meta` may carry the flat key `opaque` (the graph
 * of kept parts, their relationships and the workbook's own kept elements as JSON, `WorkbookOpaqueData`), and a sheet's `meta` the flat key `opaque` (the sheet's kept
 * elements and its page breaks and ignored errors, anchored by stable ids: `SheetOpaqueData`). A v6 client would not read any of it, would write the sheet back
 * without it on its next export, and would show a room whose drawings, pivot tables and page setup are gone: so it must not join a room that holds them, and a
 * v7 client stamps the version when it attaches and in the transaction that seeds a room. The content is written once, when a file is opened, and never edited
 * in place (the anchors are ids, so an insert or a delete needs no write), so two peers cannot lose each other's edits of it. Each part a peer wrote is verified
 * against its hash before it is used, and each value read from `meta` is rebuilt by `sanitizeWorkbookOpaque` / `sanitizeSheetOpaque` (nothing is spread).
 *
 * 8: S16 objects on the grid. A sheet's `meta` may carry the flat keys `object:<id>` (one object of the sheet's kept drawing, `SheetObject`: its kind, its anchor in the stable ids of rows
 * and columns with offsets, its size, name, alternative text, the kept parts it shows by name and hash, the verdict on its picture, and the places in the drawing's text its anchor corners are
 * written at) and `objectsRest` (how many anchors of the drawing are not objects of their own: they stay where the file put them). A v7 client would not read them: it would draw nothing, its
 * export would write the drawing back with the anchors where the file had them whatever the rows and columns did, and it would show the room differently from its peers; so it must not join a room that holds
 * them: a v8 client stamps the version when it attaches, in the transaction that seeds or replaces a room, and before it writes an object again (a sort moves the ids of rows, and an object is a place). An
 * object is written when a file is opened (and again only to follow a sort), never edited in place: where it is now is read from the order maps and the heirs every peer has, so an insert, a delete, a
 * resize or a hidden row needs no write and two peers cannot lose each other's edits. Every key is flat in a map every sheet already has (no lazily created nested map). Each value read from a peer
 * is rebuilt by `sanitizeSheetObject` (nothing is spread, the id must be the key's, at most `MAX_SHEET_OBJECTS` are read, in the order of their keys by code unit).
 *
 * 9: S17 conditional formatting. A sheet's `meta` may carry the flat keys `cf:<ruleId>` (one conditional format rule of the sheet, `CfRule`: its kind and the fields of that kind, its ranges in the stable ids of rows and
 * columns, its priority, its differential format, and its formulas as trees in stable ids with the file's text beside them). A v8 client would not read them: it would draw no conditional format, it would export the sheet
 * without them (the rules of the file are gone from the file it saves), and a delete of rows by it would leave the ids in the formulas of the rules where they were, so it would show the room differently from its peers;
 * so it must not join a room that holds them: a v9 client stamps the version when it attaches, in the transaction that seeds or replaces a room, and before it writes a rule again (a delete of rows or columns, or a rename or
 * delete of a sheet, rewrites the ids and names inside the formulas of the rules that use them: a rule is one value, so two peers editing the formulas of the same rule at once keep the last write, as two peers writing the same cell
 * do, and two peers editing different rules keep both). A rule is written when a file is opened (and again only to follow an edit of the sheets and lines its formulas name, or a sort, which moves the ids of rows: a rule is a place):
 * where its ranges are now is read from the order maps and the heirs every peer has, so an insert, a delete or a hidden row needs no write of the ranges. Every key is flat in a map every sheet already has (no lazily created
 * nested map). Each value read from a peer is rebuilt by `sanitizeCfRule` (nothing is spread, the id must be the key's, at most `MAX_CF_RULES_PER_SHEET` are read per sheet and `MAX_CF_RULES_ROOM` over the room, in the order of
 * their keys by code unit, every tree bounded in nodes and depth and every function name checked against the catalog).
 *
 * 10: S18 data validation. A sheet's `meta` may carry the flat keys `dv:<ruleId>` (one validation rule of the sheet, `DvRule`: its type and operator, its ranges in the stable ids of rows and columns, its bounds or its source
 * as formulas in stable ids with the file's text beside them or the items of a list typed in, its messages and flags) and `dvSettings` (the attributes of the file's `dataValidations` element beside its list). A v9 client
 * would not read them: it would not check an entry or offer a list, it would export the sheet without them (the validations of the file are gone from the file it saves), and a delete of rows by it would leave the ids in the
 * formulas of the rules where they were, so it would show the room differently from its peers; so it must not join a room that holds them: a v10 client stamps the version when it attaches, in the transaction that seeds or
 * replaces a room, and before it writes a rule again (a delete of rows or columns, or a rename or delete of a sheet, rewrites the ids and names inside the formulas of the rules that use them, and a sort moves the ids of
 * rows: a rule is a place). A rule is one value, so two peers editing the formulas of the same rule at once keep the last write, as two peers writing the same cell do, and two peers editing different rules keep both. Where the
 * ranges of a rule are now is read from the order maps and the heirs every peer has, so an insert, a delete or a hidden row needs no write of them. Every key is flat in a map every sheet already has (no lazily created
 * nested map). Each value read from a peer is rebuilt by `sanitizeDvRule` and `sanitizeDvSettings` (nothing is spread, the id must be the key's, at most `MAX_DV_RULES_PER_SHEET` are read per sheet and `MAX_DV_RULES_ROOM` over the
 * room, in the order of their keys by code unit, every tree bounded in nodes and depth and every function name checked against the catalog).
 *
 * 11: filters and sorts the editor keeps and writes back. A sheet's `meta` may carry the flat key `sortExtra` (`{ caseSensitive?, conditions: [...] }`: the sort the file recorded that the editor cannot apply, by cell or font colour, by an icon or by a
 * custom list, over the range of `sortRegion`), and the spec of an `extra` column filter of colour may carry `color` (`#rrggbb`, the colour of the differential format the file names). A v10 client would not read the key
 * (it would write the sheet back without the sort) and would rebuild an `extra` spec without `color` on its next write of the filter, so it must not join a room holding them: a v11 client stamps the version when it
 * attaches and in the same transaction as its first write of a filter or a sort range (`hasFilterConstructs`). The key is flat in a map every sheet already has, so two peers writing the first of it at the same time both keep theirs;
 * a sort run in the editor replaces it. Each value read from a peer is rebuilt by `sanitizeSortExtra` (nothing is spread, at most `MAX_SORT_KEYS` conditions).
 */
export const COLLAB_SCHEMA_VERSION = 11;

/** Thrown when a room was written with a newer Y workbook layout than this client understands. */
export class CollabSchemaVersionError extends Error {
  readonly roomVersion: number;
  readonly supportedVersion: number;
  constructor(roomVersion: number, supportedVersion: number = COLLAB_SCHEMA_VERSION) {
    super(
      `This collaboration room uses workbook schema version ${roomVersion}, but this editor only supports up to ` +
        `version ${supportedVersion}. Update the editor to join the room.`,
    );
    this.name = 'CollabSchemaVersionError';
    this.roomVersion = roomVersion;
    this.supportedVersion = supportedVersion;
  }
}

/** The schema version a Y.Doc was written with (1 when the key is absent or not a number). */
export function readSchemaVersion(ydoc: Y.Doc): number {
  const v = ydoc.getMap<unknown>('meta').get('schemaVersion');
  return typeof v === 'number' && Number.isFinite(v) && v >= 1 ? v : 1;
}

/** Throw a CollabSchemaVersionError when the Y.Doc was written with a newer schema than this client supports. */
export function assertSchemaVersion(ydoc: Y.Doc, supported: number = COLLAB_SCHEMA_VERSION): void {
  const version = readSchemaVersion(ydoc);
  if (version > supported) throw new CollabSchemaVersionError(version, supported);
}

export interface SheetYTypes {
  root: Y.Map<unknown>;
  meta: Y.Map<unknown>;
  /**
   * rowId → numeric display index. Storing the reverse direction lets each
   * peer write to a different rowId without colliding (rowIds are random
   * per peer). When two peers concurrently shove different rowIds at the
   * same index, both entries persist and deserialization tie-breaks by
   * (index, rowId) — both peers converge to the same final order.
   */
  rowOrder: Y.Map<number>;
  colOrder: Y.Map<number>;
  cells: Y.Map<Cell>;
  rowHeights: Y.Map<number>;
  colWidths: Y.Map<number>;
  hiddenRows: Y.Map<true>;
  hiddenCols: Y.Map<true>;
  filters: Y.Map<ColumnFilter>;
  /**
   * Merged cell regions, keyed by the composite stable-ID corner key
   * (see `mergedRegionKey`). Per-region keying lets concurrent merges of
   * different ranges converge — peers don't fight over a single array.
   */
  mergedRegions: Y.Map<MergedRegion>;
}

/** Composite key uniquely identifying a merged region by its four stable corners. */
/** Reject object keys that would poison a plain object's prototype when a key
 *  comes from peer-controlled collab data. */
function isUnsafeKey(k: string): boolean {
  return k === '__proto__' || k === 'constructor' || k === 'prototype';
}

export function mergedRegionKey(r: MergedRegion): string {
  return `${r.startRowId}:${r.startColId}:${r.endRowId}:${r.endColId}`;
}

export interface WorkbookYTypes {
  meta: Y.Map<unknown>;
  stylePool: Y.Map<CellStyle>;
  formatPool: Y.Map<CellFormat>;
  sheetIds: Y.Array<string>;
  sheets: Y.Map<Y.Map<unknown>>;
  /**
   * Comment threads, keyed `"sheetId/threadId"`. Deliberately a flat
   * top-level map rather than a child of `sheets` — the Y.UndoManager tracks
   * `sheets`, so nesting threads there would pull comment add/reply/resolve
   * into the document undo stack. Comments are intentionally not undoable.
   */
  threads: Y.Map<SheetCommentThread>;
  /** Defined names (schema 5), keyed `w:<NAME>` / `s:<sheetId>:<NAME>`; a top-level map for the same reason as `threads`. */
  names: Y.Map<unknown>;
  /** The bytes of the kept parts (schema 7), hash → `encodeOpaqueEntry`. Only ever added to; not in the undo scope. */
  opaqueParts: Y.Map<Uint8Array>;
}

/**
 * The generation of a room's content (S15): a file opened into a shared workbook replaces the content by writing it under a NEW generation, the `generation` key of the
 * base `meta` map (`{ n, id }`: n is one more than the one the opener had seen, id is the opener's own random tiebreak). Two opens at the same moment write the same key:
 * the document keeps one value, the same on every peer, so exactly one open wins and the content the other wrote (and any edit made against the old content) sits in roots
 * nobody reads. Generation 0 (no key) is the roots under their plain names. Whatever a peer wrote is validated: anything else reads as generation 0.
 */
export interface RoomGeneration {
  n: number;
  id: string;
}

const GENERATION_KEY = 'generation';
const GENERATION_ID = /^[A-Za-z0-9]{1,24}$/;
const MAX_GENERATION = 1_000_000_000;
const GENERATION_ROOTS = ['meta', 'stylePool', 'formatPool', 'sheetIds', 'sheets', 'threads', 'names', 'opaqueParts'] as const;

/** The generation the room's content is in (a validated peer value), or undefined for generation 0. */
export function readGeneration(ydoc: Y.Doc): RoomGeneration | undefined {
  const value = ydoc.getMap<unknown>('meta').get(GENERATION_KEY);
  if (typeof value !== 'object' || value === null) return undefined;
  const { n, id } = value as { n?: unknown; id?: unknown };
  return typeof n === 'number' && Number.isInteger(n) && n >= 1 && n <= MAX_GENERATION && typeof id === 'string' && GENERATION_ID.test(id) ? { n, id } : undefined;
}

/**
 * The most times a room's content can be replaced by a file open (S15). Yjs cannot remove a root type: every replacement leaves the eight root names of its generation in the
 * shared document (`ydoc.share`, on every peer) and a little state (the deletions of the emptied roots), measured at 0.27 KB and eight names a replacement for a one-cell workbook (256
 * replacements: 0.9 KB of state at the first, 70.8 KB at the 256th, 2,049 names; 60 replacements of a larger workbook: 27 KB to 70 KB, 489 names). The 256th is the last: every peer and a late
 * joiner carries about 71 KB and 2,000 names for them, and a replacement past it is refused with a clear message (start a new shared workbook).
 */
export const MAX_ROOM_GENERATIONS = 256;

/** The error of a replacement refused because the room has been replaced `MAX_ROOM_GENERATIONS` times. `code` is `room-generation-limit`. */
export class RoomGenerationLimitError extends Error {
  readonly code = 'room-generation-limit';
  constructor() {
    super(`This shared workbook has been replaced ${MAX_ROOM_GENERATIONS} times, the most a shared workbook carries (each replacement leaves names in the shared document that cannot be removed). Start a new shared workbook to open another file.`);
    this.name = 'ImportError';
  }
}

/** Throw a `RoomGenerationLimitError` when the room cannot be replaced once more. Call it before anything of a file open is changed. */
export function assertRoomReplaceable(ydoc: Y.Doc): void {
  if ((readGeneration(ydoc)?.n ?? 0) >= MAX_ROOM_GENERATIONS) throw new RoomGenerationLimitError();
}

const rootName = (base: string, generation: RoomGeneration | undefined): string => (generation === undefined ? base : `${base}@${generation.n}.${generation.id}`);

/** Return the named top-level Y types of the room's current generation. Idempotent. */
export function getWorkbookYTypes(ydoc: Y.Doc): WorkbookYTypes {
  const generation = readGeneration(ydoc);
  const name = (base: (typeof GENERATION_ROOTS)[number]): string => rootName(base, generation);
  return {
    meta: ydoc.getMap<unknown>(name('meta')),
    stylePool: ydoc.getMap<CellStyle>(name('stylePool')),
    formatPool: ydoc.getMap<CellFormat>(name('formatPool')),
    sheetIds: ydoc.getArray<string>(name('sheetIds')),
    sheets: ydoc.getMap<Y.Map<unknown>>(name('sheets')),
    threads: ydoc.getMap<SheetCommentThread>(name('threads')),
    names: ydoc.getMap<unknown>(name('names')),
    opaqueParts: ydoc.getMap<Uint8Array>(name('opaqueParts')),
  };
}

/** Empty every root that is not the current generation's (the old content, what a lost open wrote, what a stale peer wrote meanwhile): nothing reads them, and they must not fill the room. Idempotent. */
export function clearStaleGenerations(ydoc: Y.Doc): void {
  const generation = readGeneration(ydoc);
  ydoc.transact(() => {
    for (const base of GENERATION_ROOTS) {
      const current = rootName(base, generation);
      for (const name of [...ydoc.share.keys()]) {
        if (name === current || !(name.startsWith(`${base}@`) || name === base)) continue;
        if (base === 'sheetIds') {
          const array = ydoc.getArray<unknown>(name);
          array.delete(0, array.length);
        } else {
          const map = ydoc.getMap<unknown>(name);
          // (the base `meta` keeps the schema version and the generation themselves)
          for (const key of [...map.keys()]) if (name !== 'meta' || (key !== 'schemaVersion' && key !== GENERATION_KEY)) map.delete(key);
        }
      }
    }
  }, STALE_ORIGIN);
}

/** The origin of the clearing of stale roots (not an undo step; every peer may run it, the deletes are the same). */
export const STALE_ORIGIN = Symbol('spindle-sheets-stale-generation');

/** Compose the flat thread key used in the top-level `threads` Y.Map. */
export function threadKey(sheetId: string, threadId: string): string {
  return `${sheetId}/${threadId}`;
}

/** Pull out the named sub-types from a sheet's Y.Map. Caller ensures the
 *  map is shaped correctly (created via createSheetYMap or hydrated). */
export function getSheetYTypes(sheetMap: Y.Map<unknown>): SheetYTypes {
  return {
    root: sheetMap,
    meta: sheetMap.get('meta') as Y.Map<unknown>,
    rowOrder: sheetMap.get('rowOrder') as Y.Map<number>,
    colOrder: sheetMap.get('colOrder') as Y.Map<number>,
    cells: sheetMap.get('cells') as Y.Map<Cell>,
    rowHeights: sheetMap.get('rowHeights') as Y.Map<number>,
    colWidths: sheetMap.get('colWidths') as Y.Map<number>,
    hiddenRows: sheetMap.get('hiddenRows') as Y.Map<true>,
    hiddenCols: sheetMap.get('hiddenCols') as Y.Map<true>,
    filters: sheetMap.get('filters') as Y.Map<ColumnFilter>,
    mergedRegions: sheetMap.get('mergedRegions') as Y.Map<MergedRegion>,
  };
}

/**
 * Get or create the per-sheet Y.Map under workbook.sheets[sheetId], wired
 * up with all its sub-Y.Maps. Must be called inside a Y transaction.
 *
 * The order matters: we integrate the parent sheetMap into workbook.sheets
 * BEFORE setting child Y.Maps on it. Y.js handles mutations on detached
 * types in most cases, but building a tree of nested Y.Maps and then
 * integrating the root can leave the child references in an inconsistent
 * state when read back via .get() — concretely, t.cells.set then throws
 * "Cannot read properties of undefined (reading 'set')". Integrating the
 * parent first sidesteps it entirely.
 */
export function ensureSheetYMap(
  parentSheets: Y.Map<Y.Map<unknown>>,
  sheetId: string,
): Y.Map<unknown> {
  let sheetMap = parentSheets.get(sheetId);
  if (sheetMap) return sheetMap;
  sheetMap = new Y.Map<unknown>();
  parentSheets.set(sheetId, sheetMap);
  sheetMap.set('meta', new Y.Map<unknown>());
  sheetMap.set('rowOrder', new Y.Map<number>());
  sheetMap.set('colOrder', new Y.Map<number>());
  sheetMap.set('cells', new Y.Map<Cell>());
  sheetMap.set('rowHeights', new Y.Map<number>());
  sheetMap.set('colWidths', new Y.Map<number>());
  sheetMap.set('hiddenRows', new Y.Map<true>());
  sheetMap.set('hiddenCols', new Y.Map<true>());
  sheetMap.set('filters', new Y.Map<ColumnFilter>());
  sheetMap.set('mergedRegions', new Y.Map<MergedRegion>());
  return sheetMap;
}

/** The flat key of a sheet's meta that holds how many times rows or columns were inserted or deleted while the sheet keeps content (S15). */
export const OPAQUE_EDITS_KEY = 'opaqueEdits';

/** Write a sheet's kept content to its meta: the content under `opaque`, and the count of structural edits under its own flat key (an insert or a delete writes that one, not the content). */
export function writeSheetOpaque(meta: Y.Map<unknown>, value: SheetOpaqueData | undefined): void {
  const opaque = sanitizeSheetOpaque(value);
  if (!opaque) return;
  const { edits, ...content } = opaque;
  meta.set('opaque', content);
  if (edits !== undefined) meta.set(OPAQUE_EDITS_KEY, edits);
}

/** A sheet's kept content from its meta: the content (rebuilt from whatever a peer wrote) and its count of structural edits (a bounded whole number, or none). */
export function readSheetOpaque(meta: Y.Map<unknown>): SheetOpaqueData | undefined {
  const content = sanitizeSheetOpaque(meta.get('opaque'));
  const edits = editCount(meta.get(OPAQUE_EDITS_KEY));
  return content === undefined || edits === undefined ? content : { ...content, edits };
}

/** The flat keys of a sheet's meta that hold its objects (S16): `object:<id>`, one per object, and the count of anchors that are not objects. */
export const OBJECT_KEY_PREFIX = 'object:';
export const OBJECTS_REST_KEY = 'objectsRest';

/** Write objects to a sheet's meta, a key each (the others stay), and the count of the drawing's anchors that are not objects. Call inside a transaction. */
export function writeSheetObjects(meta: Y.Map<unknown>, objects: Iterable<SheetObject>, rest?: number): void {
  for (const object of objects) {
    const clean = sanitizeSheetObject(object);
    if (clean) meta.set(OBJECT_KEY_PREFIX + clean.id, clean);
  }
  if (rest !== undefined && restCount(rest) !== undefined) meta.set(OBJECTS_REST_KEY, rest);
}

/**
 * A sheet's objects from its meta, rebuilt from whatever a peer wrote: the keys that name an object, in the order of the keys by code unit (so every peer reads the same ones when there are
 * more than `MAX_SHEET_OBJECTS`, and the objects of a drawing, whose ids are zero-padded numbers, are in the order they are drawn), each value valid and its id the key's.
 */
export function readSheetObjects(meta: Y.Map<unknown>, max: number = MAX_SHEET_OBJECTS): { objects: SheetObject[] | undefined; rest: number | undefined } {
  const keys: string[] = [];
  for (const k of meta.keys()) if (k.startsWith(OBJECT_KEY_PREFIX)) keys.push(k);
  keys.sort(byCodeUnit);
  const objects: SheetObject[] = [];
  for (const k of keys) {
    if (objects.length >= max) break;
    const object = sanitizeSheetObject(meta.get(k));
    if (object !== undefined && OBJECT_KEY_PREFIX + object.id === k) objects.push(object);
  }
  return { objects: objects.length > 0 ? objects : undefined, rest: restCount(meta.get(OBJECTS_REST_KEY)) };
}

/** The flat keys of a sheet's meta that hold its conditional format rules (S17): `cf:<id>`, one per rule. */
export const CF_KEY_PREFIX = 'cf:';

/** The origin a host's replacement of a sheet's rules is written under: not an edit of the document, so the room's undo manager does not track it. */
export const CF_ORIGIN = Symbol('spindle-sheets-conditional-formats');

/** Write rules to a sheet's meta, a key each (the others stay; a rule that is the same as the key holds is not written again). Call inside a transaction. */
export function writeSheetCf(meta: Y.Map<unknown>, rules: Iterable<CfRule>): void {
  for (const rule of rules) {
    const clean = sanitizeCfRule(rule);
    if (clean === undefined) continue;
    const key = CF_KEY_PREFIX + clean.id;
    if (JSON.stringify(meta.get(key)) !== JSON.stringify(clean)) meta.set(key, clean);
  }
}

/** Make a sheet's meta hold exactly these rules: the keys of rules that are not in the list are removed, the others written when they differ. Call inside a transaction. */
export function syncSheetCf(meta: Y.Map<unknown>, rules: readonly CfRule[]): void {
  const keep = new Set(rules.map((r) => CF_KEY_PREFIX + r.id));
  for (const k of Array.from(meta.keys())) if (k.startsWith(CF_KEY_PREFIX) && !keep.has(k)) meta.delete(k);
  writeSheetCf(meta, rules);
}

/**
 * A sheet's rules from its meta, rebuilt from whatever a peer wrote: the keys that name a rule, in the order of the keys by code unit (so every peer reads the same ones when there are more than `max` rules or
 * more than `MAX_CF_RANGES_SHEET` ranges in all: the first rule that does not fit ends the list), each value valid and its id the key's.
 */
export function readSheetCf(meta: Y.Map<unknown>, max: number = MAX_CF_RULES_PER_SHEET): CfRule[] | undefined {
  const keys: string[] = [];
  for (const k of meta.keys()) if (k.startsWith(CF_KEY_PREFIX)) keys.push(k);
  keys.sort(byCodeUnit);
  const rules: CfRule[] = [];
  let ranges = MAX_CF_RANGES_SHEET;
  for (const k of keys) {
    if (rules.length >= max) break;
    const rule = sanitizeCfRule(meta.get(k), k.slice(CF_KEY_PREFIX.length));
    if (rule === undefined) continue;
    if (rule.ranges.length > ranges) break;
    ranges -= rule.ranges.length;
    rules.push(rule);
  }
  return rules.length > 0 ? rules : undefined;
}

/** The flat keys of a sheet's meta that hold its data validation rules (S18): `dv:<id>`, one per rule, and the key of the attributes of its `dataValidations` element. */
export const DV_KEY_PREFIX = 'dv:';
export const DV_SETTINGS_KEY = 'dvSettings';

/** The origin a host's replacement of a sheet's validations is written under: not an edit of the document, so the room's undo manager does not track it. */
export const DV_ORIGIN = Symbol('spindle-sheets-data-validations');

/** Write rules to a sheet's meta, a key each (the others stay; a rule that is the same as the key holds is not written again). Call inside a transaction. */
export function writeSheetDv(meta: Y.Map<unknown>, rules: Iterable<DvRule>): void {
  for (const rule of rules) {
    const clean = sanitizeDvRule(rule);
    if (clean === undefined) continue;
    const key = DV_KEY_PREFIX + clean.id;
    if (JSON.stringify(meta.get(key)) !== JSON.stringify(clean)) meta.set(key, clean);
  }
}

/** Write the attributes of a sheet's `dataValidations` element (the key is removed when there are none). Call inside a transaction. */
export function writeSheetDvSettings(meta: Y.Map<unknown>, settings: DvSettings | undefined): void {
  const clean = sanitizeDvSettings(settings);
  if (clean === undefined) {
    if (meta.has(DV_SETTINGS_KEY)) meta.delete(DV_SETTINGS_KEY);
  } else if (JSON.stringify(meta.get(DV_SETTINGS_KEY)) !== JSON.stringify(clean)) meta.set(DV_SETTINGS_KEY, clean);
}

/** Make a sheet's meta hold exactly these rules and settings: the keys of rules that are not in the list are removed, the others written when they differ. Call inside a transaction. */
export function syncSheetDv(meta: Y.Map<unknown>, rules: readonly DvRule[], settings?: DvSettings): void {
  const keep = new Set(rules.map((r) => DV_KEY_PREFIX + r.id));
  for (const k of Array.from(meta.keys())) if (k.startsWith(DV_KEY_PREFIX) && !keep.has(k)) meta.delete(k);
  writeSheetDv(meta, rules);
  writeSheetDvSettings(meta, settings);
}

/**
 * A sheet's validations from its meta, rebuilt from whatever a peer wrote: the keys that name a rule, in the order of the keys by code unit (so every peer reads the same ones when there are more than `max` rules or
 * more than `MAX_DV_RANGES_SHEET` ranges in all: the first rule that does not fit ends the list), each value valid and its id the key's.
 */
export function readSheetDv(meta: Y.Map<unknown>, max: number = MAX_DV_RULES_PER_SHEET): DvRule[] | undefined {
  const keys: string[] = [];
  for (const k of meta.keys()) if (k.startsWith(DV_KEY_PREFIX)) keys.push(k);
  keys.sort(byCodeUnit);
  const rules: DvRule[] = [];
  let ranges = MAX_DV_RANGES_SHEET;
  for (const k of keys) {
    if (rules.length >= max) break;
    const rule = sanitizeDvRule(meta.get(k), k.slice(DV_KEY_PREFIX.length));
    if (rule === undefined) continue;
    if (rule.ranges.length > ranges) break;
    ranges -= rule.ranges.length;
    rules.push(rule);
  }
  return rules.length > 0 ? rules : undefined;
}

/** The attributes of a sheet's `dataValidations` element from its meta, rebuilt. */
export const readSheetDvSettings = (meta: Y.Map<unknown>): DvSettings | undefined => sanitizeDvSettings(meta.get(DV_SETTINGS_KEY));

/** The flat keys of a sheet's meta that hold the heirs of the corners of kept ranges that a delete took away (S15): `keptHeir:r:<id>` / `keptHeir:c:<id>`, one key each so that two peers deleting at once never overwrite each other. */
const KEPT_HEIR_PREFIX = 'keptHeir:';

/**
 * The origin the heirs of a delete are written under: the room's undo manager tracks only the writes of a local edit, and an undo of a delete must not take the heirs back (the
 * delete of another peer at the same moment may have kept the corner's line out of the order maps, and the heirs are what finds the line that stays). They go out before the delete does.
 */
export const KEPT_HEIRS_ORIGIN = Symbol('spindle-sheets-kept-heirs');

/** Write heirs of deleted corners to a sheet's meta (a key each; the others stay). */
export function writeKeptHeirs(meta: Y.Map<unknown>, entries: Iterable<[string, LineHeirs]>): void {
  for (const [key, heirs] of entries) {
    const clean = sanitizeLineHeirs(heirs);
    if (clean && (key.startsWith('r:') || key.startsWith('c:'))) meta.set(KEPT_HEIR_PREFIX + key, clean);
  }
}

/** The heirs of a sheet's deleted corners from its meta, rebuilt from whatever a peer wrote (`undefined` when none). */
export function readKeptHeirs(meta: Y.Map<unknown>): KeptHeirs | undefined {
  const out: KeptHeirs = new Map();
  for (const [k, v] of meta.entries()) {
    if (out.size >= MAX_HEIR_ENTRIES) break;
    if (!k.startsWith(KEPT_HEIR_PREFIX)) continue;
    const heirs = sanitizeLineHeirs(v);
    const key = k.slice(KEPT_HEIR_PREFIX.length);
    if (heirs && (key.startsWith('r:') || key.startsWith('c:')) && key.length > 2) out.set(key, heirs);
  }
  return out.size > 0 ? out : undefined;
}

function readKeptHeirsEntries(meta: Y.Map<unknown>): Array<[string, LineHeirs]> | undefined {
  const heirs = readKeptHeirs(meta);
  return heirs === undefined ? undefined : [...heirs];
}

const COL_FORMAT_PREFIX = 'colFormat:';
const ROW_FORMAT_PREFIX = 'rowFormat:';

/** Raise `meta.schemaVersion` to this client's version (never lowers it). Idempotent; call inside a transaction before a v3 write. */
export function stampSchemaVersion(ydoc: Y.Doc): void {
  const meta = ydoc.getMap<unknown>('meta');
  if (readSchemaVersion(ydoc) < COLLAB_SCHEMA_VERSION) meta.set('schemaVersion', COLLAB_SCHEMA_VERSION);
}

/** Read a sheet's column or row default formats out of its `meta` map (keys `colFormat:<id>` / `rowFormat:<id>`). */
export function readLineFormats(meta: Y.Map<unknown>, kind: 'col' | 'row'): Array<[string, LineFormat]> {
  const prefix = kind === 'col' ? COL_FORMAT_PREFIX : ROW_FORMAT_PREFIX;
  const out: Array<[string, LineFormat]> = [];
  for (const [k, v] of meta.entries()) {
    if (!k.startsWith(prefix)) continue;
    const id = k.slice(prefix.length);
    const format = sanitizeLineFormat(v);
    if (isLineId(id) && format) out.push([id, format]);
  }
  return out;
}

/** Make a sheet's `meta` hold exactly these column or row default formats: writes only the keys that differ. */
export function syncLineFormats(meta: Y.Map<unknown>, kind: 'col' | 'row', formats: Map<string, LineFormat> | undefined): void {
  const prefix = kind === 'col' ? COL_FORMAT_PREFIX : ROW_FORMAT_PREFIX;
  for (const k of Array.from(meta.keys())) {
    if (k.startsWith(prefix) && !formats?.has(k.slice(prefix.length))) meta.delete(k);
  }
  if (!formats) return;
  for (const [id, f] of formats) {
    const clean = sanitizeLineFormat(f);
    if (!isLineId(id) || !clean) continue;
    const cur = meta.get(prefix + id) as LineFormat | undefined;
    if (!cur || cur.styleId !== clean.styleId || cur.formatId !== clean.formatId || Object.keys(cur).length !== Object.keys(clean).length) meta.set(prefix + id, clean);
  }
}

/** @deprecated kept as an alias during the transition; prefer ensureSheetYMap. */
export const createSheetYMap = (): Y.Map<unknown> => {
  // For callers that don't have the parent yet, fall back to the old shape.
  // Note: callers using this MUST integrate the returned map into a parent
  // BEFORE mutating its children, otherwise the sub-Y.Maps may be unreadable.
  const sheetMap = new Y.Map<unknown>();
  sheetMap.set('meta', new Y.Map<unknown>());
  sheetMap.set('rowOrder', new Y.Map<number>());
  sheetMap.set('colOrder', new Y.Map<number>());
  sheetMap.set('cells', new Y.Map<Cell>());
  sheetMap.set('rowHeights', new Y.Map<number>());
  sheetMap.set('colWidths', new Y.Map<number>());
  sheetMap.set('hiddenRows', new Y.Map<true>());
  sheetMap.set('hiddenCols', new Y.Map<true>());
  sheetMap.set('filters', new Y.Map<ColumnFilter>());
  sheetMap.set('mergedRegions', new Y.Map<MergedRegion>());
  return sheetMap;
};

/** Whether a sheet or workbook config holds a schema-4 property (the version is stamped before such a key is first written). */
export function hasSheetProperties(config: Pick<SheetData['config'], 'visibility' | 'tabColor' | 'zoom' | 'rtl'>): boolean {
  return config.visibility !== undefined || config.tabColor !== undefined || config.zoom !== undefined || config.rtl !== undefined;
}

/** Write a sheet's visibility, tab colour, zoom and rtl as flat keys of its `meta` map, removing the ones it does not have. Values are validated first. */
export function writeSheetProperties(meta: Y.Map<unknown>, config: Pick<SheetData['config'], 'visibility' | 'tabColor' | 'zoom' | 'rtl'>): void {
  const visibility = sanitizeVisibility(config.visibility);
  setOrDeleteKey(meta, 'visibility', visibility === 'visible' ? undefined : visibility);
  setOrDeleteKey(meta, 'tabColor', sanitizeTabColor(config.tabColor));
  setOrDeleteKey(meta, 'zoom', sanitizeZoom(config.zoom));
  setOrDeleteKey(meta, 'rtl', config.rtl === true ? true : undefined);
}

/** Write the workbook's date system and calculation settings as flat keys of the workbook `meta` map, removing the ones it does not have. */
export function writeWorkbookProperties(meta: Y.Map<unknown>, data: Pick<WorkbookData, 'date1904' | 'calcSettings'>): void {
  setOrDeleteKey(meta, 'date1904', data.date1904 === true ? true : undefined);
  const calc = sanitizeCalcSettings(data.calcSettings);
  if (calc === undefined) setOrDeleteKey(meta, 'calcSettings', undefined);
  else if (JSON.stringify(meta.get('calcSettings')) !== JSON.stringify(calc)) meta.set('calcSettings', calc);
}

function setOrDeleteKey(meta: Y.Map<unknown>, key: string, value: unknown): void {
  if (value === undefined) {
    if (meta.has(key)) meta.delete(key);
  } else if (meta.get(key) !== value) meta.set(key, value);
}

/** The sheet properties of a sheet's `meta` map, validated (a peer's value is data, never trusted). */
/** A string a peer wrote: anything else (a number, null, an object) reads as '' so nothing downstream calls a string method on it. */
function peerString(value: unknown): string {
  return typeof value === 'string' ? value : '';
}

function readSheetProperties(meta: Y.Map<unknown>): Pick<SheetData['config'], 'visibility' | 'tabColor' | 'zoom' | 'rtl'> {
  const visibility = sanitizeVisibility(meta.get('visibility'));
  const tabColor = sanitizeTabColor(meta.get('tabColor'));
  const zoom = sanitizeZoom(meta.get('zoom'));
  return {
    visibility: visibility === undefined || visibility === 'visible' ? undefined : visibility,
    tabColor,
    zoom,
    rtl: meta.get('rtl') === true ? true : undefined,
  };
}

// ============================================================================
// WorkbookData → Y.Doc  (called once on attachCollab to seed peer-zero)
// ============================================================================

export function hydrateYDocFromData(ydoc: Y.Doc, data: WorkbookData): void {
  const types = getWorkbookYTypes(ydoc);

  ydoc.transact(() => {
    types.meta.set('schemaVersion', COLLAB_SCHEMA_VERSION);
    types.meta.set('id', data.id);
    types.meta.set('name', data.name);
    // NOTE: activeSheetId is deliberately NOT stored in the Y.Doc — which
    // sheet a user is viewing is per-user view state, not shared document
    // state. Syncing it would yank every peer onto whichever sheet anyone
    // last clicked. serializeYDocToData takes the local activeSheetId as
    // an argument instead.
    types.meta.set('defaultRowHeight', data.defaultRowHeight);
    types.meta.set('defaultColWidth', data.defaultColWidth);
    writeWorkbookProperties(types.meta, data);

    for (const [styleId, style] of Object.entries(data.stylePool)) {
      types.stylePool.set(styleId, style);
    }
    if (data.formatPool) {
      for (const [formatId, format] of Object.entries(data.formatPool)) {
        types.formatPool.set(formatId, format);
      }
    }

    for (const name of data.names ?? []) {
      const clean = sanitizeNameData(name);
      if (clean) types.names.set(nameKey(clean.name, clean.scope), clean);
    }
    // what the workbook keeps as written (schema 7): the graph in `meta`, the bytes of the parts by hash
    const opaque = sanitizeWorkbookOpaque(data.opaque);
    if (opaque) types.meta.set('opaque', opaque);
    // (a part the room already holds, by its hash, is not written again: a replacement keeps the bytes it shares with the old content off the wire)
    for (const part of data.opaqueParts ?? []) if (!types.opaqueParts.has(part.hash)) types.opaqueParts.set(part.hash, encodeOpaqueEntry(part));

    for (const sheetData of data.sheets) {
      types.sheetIds.push([sheetData.id]);
      const sheetMap = ensureSheetYMap(types.sheets, sheetData.id);
      hydrateSheetYMap(sheetMap, sheetData);
      if (sheetData.threads) {
        for (const thread of sheetData.threads) {
          types.threads.set(threadKey(sheetData.id, thread.id), thread);
        }
      }
    }
  });
}

/**
 * Replace the whole content of a room with `data` in ONE transaction (a file opened into a shared workbook, S15): the sheets with their ids, cells, names, notes
 * and kept content together, so the kept content is anchored to sheets the room has. The content is written under a NEW generation (see `RoomGeneration`) and the roots
 * of the old ones are emptied, so the room's parts never add up past the caps the readers hold them to; two replaces at the same moment leave exactly one of the two, whole,
 * the same on every peer. Flat keys only, no nested map is created lazily, and the schema 7 stamp is part of the write (idempotent). Run it under an origin the undo
 * manager does not track, and clear the undo stack after.
 */
export function replaceYDocFromData(ydoc: Y.Doc, data: WorkbookData, origin: unknown): void {
  assertRoomReplaceable(ydoc);
  ydoc.transact(() => {
    const seen = readGeneration(ydoc);
    const id = Array.from({ length: 12 }, () => Math.floor(Math.random() * 36).toString(36)).join('');
    // the content goes under a new generation: the key is written first, so the types below are the new roots
    ydoc.getMap<unknown>('meta').set(GENERATION_KEY, { n: (seen?.n ?? 0) + 1, id });
    stampSchemaVersion(ydoc);
    hydrateYDocFromData(ydoc, data);
    clearStaleGenerations(ydoc);
  }, origin);
}

function hydrateSheetYMap(sheetMap: Y.Map<unknown>, data: SheetData): void {
  const t = getSheetYTypes(sheetMap);

  // meta
  t.meta.set('id', data.id);
  t.meta.set('name', data.name);
  t.meta.set('rowCount', data.rowCount);
  t.meta.set('colCount', data.colCount);
  if (data.config.frozenRows !== undefined) {
    t.meta.set('frozenRows', data.config.frozenRows);
  }
  if (data.config.frozenCols !== undefined) {
    t.meta.set('frozenCols', data.config.frozenCols);
  }
  if (data.config.showGridLines !== undefined) {
    t.meta.set('showGridLines', data.config.showGridLines);
  }
  writeSheetProperties(t.meta, data.config);
  if (data.config.defaultRowHeight !== undefined) {
    t.meta.set('defaultRowHeight', data.config.defaultRowHeight);
  }
  if (data.config.defaultColWidth !== undefined) {
    t.meta.set('defaultColWidth', data.config.defaultColWidth);
  }
  if (data.config.sortOrder) {
    t.meta.set('sortOrder', data.config.sortOrder);
  }
  if (data.config.mergedRegions) {
    for (const region of data.config.mergedRegions) {
      t.mergedRegions.set(mergedRegionKey(region), region);
    }
  }

  // rowOrder / colOrder: wire format is sparse Array<[idx, id]>; store as
  // Y.Map<rowId, idx>.
  if (data.rowOrder) {
    for (const [idx, id] of data.rowOrder) {
      t.rowOrder.set(id, idx);
    }
  }
  if (data.colOrder) {
    for (const [idx, id] of data.colOrder) {
      t.colOrder.set(id, idx);
    }
  }

  // cells — keys are already stable-form when rowOrder is present.
  for (const { key, cell } of data.cells) {
    t.cells.set(key, cell);
  }

  // ID-keyed config maps. These come through SheetData.config in
  // stable-form ([rowId, value] entries) when rowOrder is present.
  if (data.config.rowHeights) {
    for (const [key, h] of data.config.rowHeights) {
      if (typeof key === 'string') t.rowHeights.set(key, h);
    }
  }
  if (data.config.colWidths) {
    for (const [key, w] of data.config.colWidths) {
      if (typeof key === 'string') t.colWidths.set(key, w);
    }
  }
  if (data.config.hiddenRows) {
    for (const key of data.config.hiddenRows) {
      if (typeof key === 'string') t.hiddenRows.set(key, true);
    }
  }
  if (data.config.hiddenCols) {
    for (const key of data.config.hiddenCols) {
      if (typeof key === 'string') t.hiddenCols.set(key, true);
    }
  }
  if (data.config.filters) {
    for (const [key, filter] of data.config.filters) {
      if (typeof key === 'string') (t.filters as Y.Map<unknown>).set(key, filterToJson(filter));
    }
  }
  writeSheetOpaque(t.meta, data.config.opaque);
  writeSheetObjects(t.meta, data.config.objects ?? [], data.config.objectsRest);
  writeKeptHeirs(t.meta, data.config.keptHeirs ?? []);
  writeSheetCf(t.meta, data.config.cfRules ?? []);
  writeSheetDv(t.meta, data.config.dvRules ?? []);
  writeSheetDvSettings(t.meta, data.config.dvSettings);
  if (data.config.autoFilter) t.meta.set('autoFilter', { ...data.config.autoFilter });
  if (data.config.sortRegion) t.meta.set('sortRegion', { ...data.config.sortRegion });
  const sortExtra = sanitizeSortExtra(data.config.sortExtra);
  if (sortExtra) t.meta.set('sortExtra', sortExtra);
  if (data.config.colStyles) {
    for (const [key, format] of data.config.colStyles) {
      const clean = sanitizeLineFormat(format);
      if (isLineId(key) && clean) t.meta.set(COL_FORMAT_PREFIX + key, clean);
    }
  }
  if (data.config.rowStyles) {
    for (const [key, format] of data.config.rowStyles) {
      const clean = sanitizeLineFormat(format);
      if (isLineId(key) && clean) t.meta.set(ROW_FORMAT_PREFIX + key, clean);
    }
  }
}

/** Code-unit order: the same on every peer and every runtime (`localeCompare` follows the ICU collation of the runtime). Only called for two different keys of a map. */
const byCodeUnit = (a: string, b: string): number => (a < b ? -1 : 1);

/**
 * Read a Y.Map<id, idx> back into the SheetData sparse Array<[idx, id]>
 * form. Sorting by (idx, id in code-unit order) ensures deterministic tie-breaks
 * across peers when two ids end up at the same display index (two peers inserting or
 * deleting at once, an undo of an edit that another peer edited after it): the model holds one
 * id for an index, the last of the tie. The order of ids is the code units, not `localeCompare`
 * (the collation of the ICU a runtime has), so the same state is the same grid on every
 * peer whatever runtime it runs on.
 */
function serializeOrderMap(map: Y.Map<number>): Array<[number, string]> {
  const entries: Array<[number, string]> = [];
  for (const [id, idx] of map.entries()) entries.push([idx, id]);
  entries.sort(([a, ia], [b, ib]) => a - b || byCodeUnit(ia, ib));
  return entries;
}

// ============================================================================
// Y.Doc → WorkbookData  (called on attach to seed a late joiner)
// ============================================================================

/**
 * Read the Y.Doc back into WorkbookData.
 *
 * `activeSheetId` is NOT in the Y.Doc (per-user view state) — the caller
 * passes its local value. It's resolved against the actual sheet list:
 * if the local active sheet has been deleted by a peer, the result snaps
 * to the first sheet so consumers never get a dangling reference.
 */
export function serializeYDocToData(
  ydoc: Y.Doc,
  selection?: Selection,
  activeSheetId?: string,
): WorkbookData {
  const t = getWorkbookYTypes(ydoc);

  const stylePool: Record<string, CellStyle> = {};
  for (const [k, v] of t.stylePool.entries()) {
    if (isUnsafeKey(k)) continue; // guard against __proto__/constructor from a peer
    stylePool[k] = v;
  }
  const formatPool: Record<string, CellFormat> = {};
  for (const [k, v] of t.formatPool.entries()) {
    if (isUnsafeKey(k)) continue;
    formatPool[k] = v;
  }

  const sheets: SheetData[] = [];
  for (const sheetId of t.sheetIds.toArray()) {
    const sheetMap = t.sheets.get(sheetId);
    if (!sheetMap) continue;
    sheets.push(serializeSheetYMap(sheetMap));
  }
  // a room holds at most `MAX_ROOM_OBJECTS` objects over all its sheets (each sheet's read is cut to its own cap): the first ones, in the order of the sheets and of the objects, which every
  // peer has the same, so a peer that spreads objects over many sheets cannot make the room carry more; what is left out is counted as anchors that stay, as a file's is
  const capped = capObjectsForRoom(sheets.map((s) => ({ name: s.name, objects: s.config.objects, rest: s.config.objectsRest })));
  sheets.forEach((s, i) => {
    s.config.objects = capped.sheets[i].objects;
    s.config.objectsRest = capped.sheets[i].rest;
  });

  // a room holds at most `MAX_CF_RULES_ROOM` rules and `MAX_CF_RAW_ROOM` characters of their original text over all its sheets (each sheet's read is cut to its own cap): the first ones, in the order of the sheets and of the keys, which every peer has the same
  const cfCapped = capCfForRoom(sheets.map((s) => ({ name: s.name, rules: s.config.cfRules })));
  sheets.forEach((s, i) => {
    s.config.cfRules = cfCapped.rules[i];
  });

  // the same for the validations: at most `MAX_DV_RULES_ROOM` over all the sheets, the first ones in the order of the sheets and of the keys
  const dvCapped = capDvForRoom(sheets.map((s) => ({ name: s.name, rules: s.config.dvRules })));
  sheets.forEach((s, i) => {
    s.config.dvRules = dvCapped.rules[i];
  });

  // Comment threads live in a flat top-level map keyed "sheetId/threadId";
  // demux them back onto each sheet.
  const threadsBySheet = new Map<string, SheetCommentThread[]>();
  for (const [key, thread] of t.threads.entries()) {
    const slash = key.indexOf('/');
    if (slash === -1) continue;
    const sid = key.slice(0, slash);
    let list = threadsBySheet.get(sid);
    if (!list) {
      list = [];
      threadsBySheet.set(sid, list);
    }
    list.push(thread);
  }
  for (const sheet of sheets) {
    const list = threadsBySheet.get(sheet.id);
    if (list && list.length > 0) sheet.threads = list;
  }

  let resolvedActive = activeSheetId ?? '';
  if (!resolvedActive || !sheets.some((s) => s.id === resolvedActive)) {
    resolvedActive = sheets[0]?.id ?? '';
  }

  return {
    id: peerString(t.meta.get('id')),
    name: peerString(t.meta.get('name')),
    activeSheetId: resolvedActive,
    defaultRowHeight: sanitizeSize(t.meta.get('defaultRowHeight')) ?? 20,
    defaultColWidth: sanitizeSize(t.meta.get('defaultColWidth')) ?? 100,
    stylePool,
    formatPool,
    sheets,
    selection,
    date1904: t.meta.get('date1904') === true ? true : undefined,
    calcSettings: sanitizeCalcSettings(t.meta.get('calcSettings')),
    names: readNames(t.names),
    opaque: sanitizeWorkbookOpaque(t.meta.get('opaque')),
  };
}

/**
 * The names of the `names` map, checked (a peer's value is data, never trusted): a value that is not a valid name, or whose key is not the key
 * its own name and scope give, is left out; so is everything past `MAX_DEFINED_NAMES`. Sorted by key (not by the locale, not by the order this
 * replica received them in), so every peer gets the same list. The scopes that are not sheets here are left out when the workbook loads them.
 */
export function readNames(map: Y.Map<unknown>): DefinedNameData[] | undefined {
  const found: Array<[string, DefinedNameData]> = [];
  for (const [key, value] of map.entries()) {
    const clean = sanitizeNameData(value);
    if (clean && key === nameKey(clean.name, clean.scope)) found.push([key, clean]);
  }
  if (found.length === 0) return undefined;
  found.sort(([a], [b]) => (a < b ? -1 : 1)); // (keys of a map are unique)
  return found.slice(0, MAX_DEFINED_NAMES).map(([, data]) => data);
}

/**
 * The scope of a sheet-local name key (`s:<sheetId>:<NAME>`: a name has no colon, so the scope ends at the last one), or undefined for a workbook
 * name or anything else.
 */
function scopeOfNameKey(key: string): string | undefined {
  return key.startsWith('s:') ? key.slice(2, key.lastIndexOf(':')) : undefined;
}

/**
 * Removes the keys of names local to a sheet that is no longer in the room. Deleting a sheet removes its names, but a name added to it at the same
 * moment by another peer arrives after that and stays as a key nobody reads (`readNames` leaves it out: its sheet is not there). Runs when a client
 * joins and with the next write of a name; idempotent (peers that both remove a key converge), and it creates nothing. Returns how many were removed.
 */
export function dropOrphanNameKeys(ydoc: Y.Doc, sheetIds: ReadonlySet<string>): number {
  const yNames = getWorkbookYTypes(ydoc).names;
  const orphans: string[] = [];
  for (const key of yNames.keys()) {
    const scope = scopeOfNameKey(key);
    if (scope !== undefined && !sheetIds.has(scope)) orphans.push(key);
  }
  if (orphans.length > 0) ydoc.transact(() => orphans.forEach((key) => yNames.delete(key)));
  return orphans.length;
}

/** The sheet a thread key belongs to (`"sheetId/threadId"`), or undefined for a key that has no sheet part. */
function sheetOfThreadKey(key: string): string | undefined {
  const slash = key.indexOf('/');
  return slash === -1 ? undefined : key.slice(0, slash);
}

/** The threads of the room whose sheet the room holds (what a file open adds to; a key of a deleted sheet is nobody's thread). */
export function threadsOfRoomSheets(ydoc: Y.Doc): SheetCommentThread[] {
  const { threads, sheets } = getWorkbookYTypes(ydoc);
  const held: SheetCommentThread[] = [];
  for (const [key, thread] of threads.entries()) {
    const sheetId = sheetOfThreadKey(key);
    if (sheetId !== undefined && sheets.has(sheetId)) held.push(thread);
  }
  return held;
}

/**
 * Removes the thread keys of a sheet that is no longer in the room. Deleting a sheet removes its threads, but a thread another peer wrote to it
 * at the same moment (a reply, a resolve) arrives after that and stays as a key nobody reads (`serializeYDocToData` leaves it out: its sheet is
 * not there), and it counts against what a file open may add. Runs when a client joins and with the next write of a thread; idempotent (peers
 * that both remove a key converge), and it creates nothing. Returns how many were removed.
 */
export function dropOrphanThreadKeys(ydoc: Y.Doc): number {
  const { threads, sheets } = getWorkbookYTypes(ydoc);
  const orphans: string[] = [];
  for (const key of threads.keys()) {
    const sheetId = sheetOfThreadKey(key);
    if (sheetId === undefined || !sheets.has(sheetId)) orphans.push(key);
  }
  if (orphans.length > 0) ydoc.transact(() => orphans.forEach((key) => threads.delete(key)));
  return orphans.length;
}

function serializeSheetYMap(sheetMap: Y.Map<unknown>): SheetData {
  const t = getSheetYTypes(sheetMap);

  const rowOrderEntries = serializeOrderMap(t.rowOrder);
  const colOrderEntries = serializeOrderMap(t.colOrder);

  const cells: Array<{ key: string; cell: Cell }> = [];
  for (const [key, cell] of t.cells.entries()) {
    cells.push({ key, cell });
  }

  // (a peer's size is data: one that is not a positive finite number is dropped, a huge one cut to the limit)
  const rowHeights: Array<[string, number]> = [];
  for (const [k, v] of t.rowHeights.entries()) {
    const h = sanitizeSize(v);
    if (h !== undefined) rowHeights.push([k, h]);
  }
  const colWidths: Array<[string, number]> = [];
  for (const [k, v] of t.colWidths.entries()) {
    const w = sanitizeSize(v);
    if (w !== undefined) colWidths.push([k, w]);
  }
  const rowCount = sanitizeRowCount(t.meta.get('rowCount')) ?? 1000;
  const colCount = sanitizeColCount(t.meta.get('colCount')) ?? 100;

  const hiddenRows: string[] = [];
  for (const k of t.hiddenRows.keys()) hiddenRows.push(k);
  const hiddenCols: string[] = [];
  for (const k of t.hiddenCols.keys()) hiddenCols.push(k);

  const filters: Array<[string, ColumnFilter]> = [];
  // (a filter of a peer is rebuilt: one that is not valid is dropped)
  for (const [k, v] of t.filters.entries()) {
    const clean = sanitizeColumnFilter(v);
    if (clean !== undefined) filters.push([k, clean]);
  }

  const colStyles = readLineFormats(t.meta, 'col');
  const rowStyles = readLineFormats(t.meta, 'row');
  const objectsRead = readSheetObjects(t.meta);

  // Read merged regions back as an array, sorted by composite key so every
  // peer agrees on iteration order (drives selection / first-match lookups).
  const mergedRegionEntries: Array<[string, MergedRegion]> = [];
  for (const [k, v] of t.mergedRegions.entries()) mergedRegionEntries.push([k, v]);
  mergedRegionEntries.sort(([a], [b]) => byCodeUnit(a, b));
  const mergedRegions = mergedRegionEntries.map(([, v]) => v);

  return {
    id: peerString(t.meta.get('id')),
    name: peerString(t.meta.get('name')),
    cells,
    rowOrder: rowOrderEntries,
    colOrder: colOrderEntries,
    config: {
      rowHeights: rowHeights.length ? rowHeights : undefined,
      colWidths: colWidths.length ? colWidths : undefined,
      hiddenRows: hiddenRows.length ? hiddenRows : undefined,
      hiddenCols: hiddenCols.length ? hiddenCols : undefined,
      frozenRows: sanitizeFrozen(t.meta.get('frozenRows'), rowCount),
      frozenCols: sanitizeFrozen(t.meta.get('frozenCols'), colCount),
      showGridLines: typeof t.meta.get('showGridLines') === 'boolean' ? (t.meta.get('showGridLines') as boolean) : undefined,
      ...readSheetProperties(t.meta),
      defaultRowHeight: sanitizeSize(t.meta.get('defaultRowHeight')),
      defaultColWidth: sanitizeSize(t.meta.get('defaultColWidth')),
      sortOrder: sanitizeSortOrder(t.meta.get('sortOrder')),
      filters: filters.length ? filters : undefined,
      autoFilter: sanitizeRegion(t.meta.get('autoFilter')),
      sortRegion: sanitizePlainRegion(t.meta.get('sortRegion')),
      sortExtra: sanitizeSortExtra(t.meta.get('sortExtra')),
      colStyles: colStyles.length ? colStyles : undefined,
      rowStyles: rowStyles.length ? rowStyles : undefined,
      mergedRegions: mergedRegions.length ? mergedRegions : undefined,
      opaque: readSheetOpaque(t.meta),
      objects: objectsRead.objects,
      objectsRest: objectsRead.rest,
      keptHeirs: readKeptHeirsEntries(t.meta),
      cfRules: readSheetCf(t.meta),
      dvRules: readSheetDv(t.meta),
      dvSettings: readSheetDvSettings(t.meta),
    },
    rowCount,
    colCount,
  };
}
