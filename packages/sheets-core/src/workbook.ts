// Workbook model

import type { Workbook, Sheet, Cell, Range, MergedRegion, Selection, CellValue, SortOrder, RangeDependency, CircularReferenceMode, CellFormat, CellStyle, EventType, EventHandler, CalcSettings, SheetVisibility, FormulaDependencies, SheetConfig } from './types';
import { SheetImpl } from './sheet';
import { EventEmitter } from './event-emitter';
import { FormulaGraphImpl } from './formula-graph';
import { SpillIndex, blanksAsZero, fitToExtent, isPlainReference } from './spill';
import type { SpillRegion } from './spill';
import { StylePool } from './style-pool';
import { FormatPool } from './format-pool';
import { SortManager } from './features/sort';
import { getCellKey, getStableCellKey, parseCellKeyInto, parseStableCellKey } from './utils/cell-key';
import { FormulaParser } from './formula-parser';
import type { ParseResult, ParsedFormulaNode, RangeReference, StableFormulaNode, SheetResolver } from './formula-parser';
import { getRegisteredFunctionNames } from './formula-parser/functions';
import {
  DefinedNameError,
  DefinedNameTable,
  assertValidName,
  buildNameAst,
  expandNames,
  hasRelativeReference,
  hasRoomForName,
  lookupName,
  nameKey,
  nameText,
  parseDefinition,
  refsToMissingSheets,
  sanitizeNameData,
  type DefinedName,
  type DefinedNameData,
  type NameEntry,
  type NameExpansionContext,
} from './defined-names';
import { DEFINED_NAME_MAX_REFERS_TO, MAX_DEFINED_NAMES, PRINT_AREA_NAME, PRINT_TITLES_NAME, foldDefinedName, isKeptBuiltinName as isKeptBuiltin } from '@b32nio/spindle-shared';
import * as Y from 'yjs';
import { SEED_ORIGIN, attachCollabToWorkbook } from './collab/binding';
import { CollabBlockedError, getCollabBlockers } from './collab/blockers';
import type { CollabHandle, AttachCollabOptions } from './collab/binding';
import {
  getWorkbookYTypes,
  getSheetYTypes,
  ensureSheetYMap,
  stampSchemaVersion,
  dropOrphanNameKeys,
  dropOrphanThreadKeys,
  threadsOfRoomSheets,
  syncLineFormats,
  hasSheetProperties,
  writeSheetProperties,
  writeWorkbookProperties,
  threadKey,
  mergedRegionKey,
  OPAQUE_EDITS_KEY,
  writeSheetOpaque,
  writeSheetObjects,
  writeKeptHeirs,
  writeSheetCf,
  syncSheetCf,
  writeSheetDv,
  syncSheetDv,
  KEPT_HEIRS_ORIGIN,
  CF_ORIGIN,
  DV_ORIGIN,
  replaceYDocFromData,
  assertRoomReplaceable,
} from './collab/y-schema';
import { isLineId, sanitizeLineFormat } from './line-format';
import { isOpaqueHash, type OpaquePart } from '@b32nio/spindle-shared/opaque';
import { keptAnchorLine, resolveKept } from './kept-resolve';
import { cornerIds, heirsForDelete, sanitizeHeirs, type Axis, type LineHeirs } from './kept-heirs';
import { moveRowIds, type OpaqueAnchorData } from './opaque-refs';
import { MAX_ROOM_OBJECTS, capObjectsForRoom, moveObjectRowIds, restCount, sanitizeSheetObjects, type ObjectsLeftOut, type RecordedDrawing, type SheetObject } from './objects';
import { MAX_CF_RAW_ROOM, MAX_CF_RULES_ROOM, capCfForRoom, cfCornerIds, cfFormulasOf, mapCfTrees, moveAstRowIds, moveCfRowIds, retargetAstCellsForDelete, sanitizeCfRules, type CfLeftOut, type CfRule } from './conditional-format';
import { MAX_DV_RULES_ROOM, capDvForRoom, dvFormulasOf, mapDvTrees, sanitizeDvRules, sanitizeDvSettings, type DvLeftOut, type DvRule, type DvSettings } from './data-validation';
import { stampOf } from './stamp';
import { createDvChecker, type DvChecker, type DvLimits, type DvRunner } from './dv-check';
import { CF_ERROR_VALUES, MAX_CF_RUN_OUTPUT, createCfPainter, type CfHost, type CfPainter, type CfPainterOptions, type CfRunner } from './cf-eval';
import { capPartsForRoom, sanitizeSheetOpaque, sanitizeWorkbookOpaque, type PartsLeftOut, sheetItems, workbookItems, type OpaquePartAnchors, type PreservedContent, type WorkbookOpaqueData } from './opaque';
import { SheetNames, foldSheetName } from './sheet-names';
import {
  sameCalcSettings,
  sanitizeCalcSettings,
  sanitizeColCount,
  sanitizeFrozen,
  sanitizeRowCount,
  sanitizeSize,
  sanitizeSortOrder,
  sanitizeTabColor,
  sanitizeVisibility,
  sanitizeZoom,
} from './sheet-properties';
import { filterToJson, sanitizeColumnFilter, sanitizeHyperlink, sanitizePlainRegion, sanitizeRegion, sanitizeSortExtra } from './filters';
import { sharedHolding, takeWithinSharedLimits, type CommentStore, type CommentMutationEvent, type SheetCommentThread } from './comments';
import {
  toStableAst,
  fromStableAst,
  renderStableAst,
  collectStableDependencies,
  formulaIsVolatile,
  formulaIsValueVolatile,
  renameSheetsInAst,
  cloneStableAst,
  deleteSheetRefsInAst,
  shrinkThreeDSpansForDelete,
  StableRefDeletedError,
  retargetRangesForDelete,
  WHOLE_AXIS_ID,
  walkStableAst,
  type StableCellRef,
} from './formula-parser/stable-ast';
import { shiftFormulaRefs, type StructuralEdit } from './formula-parser/ref-shift';
import { SLICE_CELLS, runPaced, runToEnd, type Pace, type Steps } from './slices';

/** The text of all the definitions of a workbook that is read: a hostile document or peer cannot make a load cost more. */
const MAX_NAME_TEXT_TOTAL = 4_000_000;
/** The most names one formula's graph entry expands (each name once; a chain of names must not cost more). */
const MAX_NAME_EXPANSIONS = 256;

/** The comment threads of an imported sheet, each with the 0-based cell it is anchored to. */
export type ThreadEntries = ReadonlyArray<{ row: number; col: number; thread: Omit<SheetCommentThread, 'anchor'> }>;

/** What a file open left out of its copy by a shared workbook's comment limits (`comments.ts`): whole threads, and comments cut from long threads. */
export interface ThreadsLeftOut {
  threadsLeftOut: number;
  commentsCut: number;
}

/** What `addDefinedName` takes. */
export interface NewDefinedName {
  name: string;
  /** What the name refers to (a reference, a constant or a formula; see `addDefinedName`). */
  refersTo: string;
  /** The id of the sheet the name is local to; absent: workbook scope. */
  scope?: string;
  hidden?: boolean;
  comment?: string;
}

/** What `updateDefinedName` changes (a field that is not there is kept). */
export interface DefinedNamePatch {
  name?: string;
  refersTo?: string;
  hidden?: boolean;
  comment?: string;
}

/** A whole-column/row range spanning more rows or columns than this is trimmed to the used range on its bounded axis too. */
const WHOLE_AXIS_TRIM_SPAN = 1024;

// Snapshot for undo/redo
interface WorkbookSnapshot {
  sheets: Map<string, SheetSnapshot>;
  names: NameEntry[];
  activeSheetId: string;
  selection: Selection;
}

interface SheetSnapshot {
  id: string;
  name: string;
  cells: Map<string, Cell>; // key: "rowId:colId"
  rowOrder: Map<number, string>;
  colOrder: Map<number, string>;
  config: Sheet['config'];
  rowCount: number;
  colCount: number;
}

/** A number for the heirs map a sheet holds now (a new map, which every change of them makes, is a new number): `0` for none. */
const heirsStamp = stampOf;

/** What an edit of kept anchors changed: the sheets whose kept content did, whether the kept graph did, and the objects of the sheet that a sort moved (the rules that a sort moved are `pendingCf`'s). */
interface KeptChanges {
  touched: SheetImpl[];
  graphChanged: boolean;
  movedObjects?: { sheet: SheetImpl; objects: SheetObject[] };
}

export class WorkbookImpl implements Workbook {
  id: string;
  name: string;
  sheets: Map<string, Sheet> = new Map();
  activeSheetId: string;
  defaultRowHeight: number;
  defaultColWidth: number;
  /** The 1904 date system: serial 0 is 1904-01-01 (see `WorkbookData.date1904`). Set with `setDate1904`. */
  date1904 = false;
  /** The workbook's calculation settings, stored and written back (not applied: see `CalcSettings`). */
  calcSettings?: CalcSettings;
  /** What the workbook keeps as written: the graph of kept parts and its own elements (S15). The bytes are `opaqueParts`. Replaced whole, never edited. */
  opaque?: WorkbookOpaqueData;
  /** The bytes of the kept parts by hash (content-addressed). */
  opaqueParts: Map<string, OpaquePart> = new Map();

  private events: EventEmitter = new EventEmitter();
  private formulaGraph: FormulaGraphImpl = new FormulaGraphImpl();
  private spillIndexes: Map<string, SpillIndex> = new Map(); // per-sheet spill overlay
  private spillSeeds: string[] = []; // footprint cells to recheck after a spill changes
  private stylePool: StylePool = new StylePool();
  private formatPool: FormatPool = new FormatPool();
  private formulaParser: FormulaParser = new FormulaParser();
  private selection: Selection = {
    ranges: [],
    activeCell: { row: 0, col: 0 },
  };
  private circularReferenceMode: CircularReferenceMode = 'zero';
  private circularSeen: string[] = []; // cells that hit a cycle while evaluating outside a graph pass
  private evaluatingCells: Set<string> = new Set(); // Track cells being evaluated to detect circular references
  private undoStack: WorkbookSnapshot[] = [];
  private redoStack: WorkbookSnapshot[] = [];
  private maxHistorySize = 50; // Limit history size to prevent memory issues
  private isUndoing = false; // Flag to prevent recording history during undo/redo
  private isRedoing = false;
  private historyCoalescing = false; // true until the microtask after the last recorded snapshot
  private isBatching = false; // Flag to track if we're in a batch operation
  // Set by attachCollab; consulted in places that need to know whether the
  // workbook is currently sourcing state from a Y.Doc.
  private collabHandle: CollabHandle | null = null;
  /** Abort controller of an attachCollab() that has not resolved yet. */
  private pendingAttach: AbortController | null = null;
  // True while _reloadFromCollab is rebuilding internal state from a remote
  // Y.Doc update. Mirror calls in mutation methods short-circuit when set,
  // otherwise we'd echo every remote write back over the wire.
  private isApplyingRemoteChange = false;
  /**
   * The names the sheets hold, folded, as `normaliseSheetNames` left them: a sheet is added at the end of the order, and the names of the
   * sheets before it do not depend on it, so `addSheet` claims its name here in O(1) instead of recomputing every name.
   */
  private claimedNames = new SheetNames();
  /** The sheets whose cell store has held a formula (never stale-low: see `CellMap.maybeFormulas`), so the scan for a sheet's references does not visit the rest. */
  private readonly formulaSheetIds = new Set<string>();
  /** The defined names (named ranges, constants, formulas, print areas and titles): see `defined-names.ts`. */
  private readonly names = new DefinedNameTable();
  /** What `_cfValuesGeneration` counts: changes of the names, the sheets and the document as a whole (the events that say so), and what it has seen of each sheet. */
  private cfEpoch = 0;
  private cfGeneration = 0;
  private cfSeen = new Map<Sheet, { content: number; rules: unknown; heirs: unknown }>();
  private cfSeenEpoch = -1;
  private cfSeenDate = false;

  constructor(id: string, name: string) {
    this.id = id;
    this.name = name;
    this.defaultRowHeight = 20;
    this.defaultColWidth = 100;
    // (what a conditional format painter's formulas are made from changes with the names, the sheets and the document as a whole: see `_cfValuesGeneration`)
    for (const event of ['workbookChange', 'sheetAdd', 'sheetDelete', 'sheetRename'] as const) this.events.on(event, () => void this.cfEpoch++);

    // Create default sheet
    const defaultSheet = this.addSheet('Sheet1');
    this.activeSheetId = defaultSheet.id;
  }

  /** A sheet named `name`; a name another sheet has (any case) gets ` (2)`, ` (3)`, ... so names stay unique. */
  addSheet(requested: string): Sheet {
    // (the name this method gives is the name it stores: only a clash with a concurrent peer is repaired later, by `normaliseSheetNames`)
    const name = this.claimedNames.claim(requested);
    const id = `sheet_${Date.now()}_${Math.random().toString(36).substr(2, 9)}`;
    const sheet = new SheetImpl(id, name);
    this.sheets.set(id, sheet);
    this.wireCommentListener(sheet);
    this.attachStructureListenerIfNeeded(sheet);
    this.mirrorSheetAdd(id, name, sheet);
    // A formula that referenced this sheet by name before it existed holds a
    // deferred (#REF!) ref with only a sentinel dependency. Re-parse those
    // formulas now that the sheet exists so the ref binds to real ids and a real
    // dependency — recovering the value AND reactive tracking of the target cell.
    // Guarded to >1 sheet so the constructor's first addSheet is a no-op.
    if (this.sheets.size > 1 && !this.isApplyingRemoteChange) {
      this.rebindFormulasReferencingSheet(name);
    }
    this.events.emit('sheetAdd', { sheetId: id, name });
    return sheet;
  }

  /**
   * Re-parse every formula whose text mentions `sheetName`, re-registering its
   * dependencies and recomputing. Used when a sheet is (re)created so a formula
   * that referenced it while it was absent stops being a permanent #REF!.
   */
  private rebindFormulasReferencingSheet(sheetName: string): void {
    const needle = foldSheetName(sheetName);
    // Collect first — setFormula mutates cells, so don't re-parse mid-iteration.
    const targets: Array<{ sheetId: string; row: number; col: number; formula: string }> = [];
    for (const sheetId of this.formulaSheetIds) {
      // (every place that removes a sheet takes it out of `formulaSheetIds` too)
      const sheet = this.sheets.get(sheetId) as SheetImpl;
      for (const [row, col, cell] of sheet.entries()) {
        if (cell.formula && !cell.cachedOnly && foldSheetName(cell.formula).includes(needle)) {
          targets.push({ sheetId, row, col, formula: cell.formula });
        }
      }
    }
    if (targets.length === 0) return;
    const wasUndoing = this.isUndoing;
    this.isUndoing = true; // re-binding is not a user edit — don't record history
    try {
      for (const t of targets) this.setFormula(t.sheetId, t.row, t.col, t.formula);
    } finally {
      this.isUndoing = wasUndoing;
    }
  }

  /**
   * Return the comment store for a sheet (defaults to the active sheet).
   * Re-fetch this after any reload — a remote update replaces the SheetImpl.
   */
  getCommentStore(sheetId?: string): CommentStore {
    return this.getSheet(sheetId).comments;
  }

  deleteSheet(sheetId: string): void {
    if (this.sheets.size <= 1) {
      throw new Error('Cannot delete the last sheet');
    }
    // Every refusal comes before the first change: the shrinking of 3D references below edits the formulas in place.
    const deletedName = this.getSheet(sheetId).name;
    if (this.isSheetVisible(sheetId) && this.getVisibleSheetIds().length <= 1) {
      throw new Error('Cannot delete the last visible sheet');
    }
    // A 3D reference whose first or last sheet is the one going away shrinks
    // inward (Excel's rule) rather than turning to #REF!.
    const order = this.getSheetNames();
    for (const sheet of this.sheets.values()) {
      for (const [, , cell] of sheet.entries()) {
        if (cell.formulaAst) shrinkThreeDSpansForDelete(cell.formulaAst, deletedName, order);
      }
    }
    // the same for the formulas of the conditional format rules (a copy is edited)
    this.rewriteCfTrees((tree) => {
      const copy = cloneStableAst(tree);
      shrinkThreeDSpansForDelete(copy, deletedName, order);
      return JSON.stringify(copy) === JSON.stringify(tree) ? undefined : copy;
    });
    // The names local to the sheet go with it; a name that referred to it now refers to `#REF!` (Excel's rule)
    const namesChanged = this.dropNamesOfDeletedSheet(sheetId, deletedName, order);
    this.sheets.delete(sheetId);
    this.formulaSheetIds.delete(sheetId);
    // A name the deleted sheet held may now go to a sheet that was suffixed for it: its references follow like a rename
    const repaired = this.normaliseSheetNames();
    namesChanged.push(...this.rewriteSheetNamesInFormulas(repaired));
    if (this.activeSheetId === sheetId) {
      // Switch to first available visible sheet (local view state).
      // (the last sheet with a tab cannot be deleted, so one is left)
      this.activeSheetId = this.getVisibleSheetIds()[0];
    }
    this.mirrorSheetDelete(sheetId);
    this.mirrorNames(namesChanged);
    this.flushPendingCf();
    // Formulas on other sheets that referenced the deleted one must now
    // recompute to #REF!.
    this.recalculateAllFormulas();
    this.events.emit('sheetDelete', { sheetId });
  }

  getSheet(sheetId?: string): SheetImpl {
    const id = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(id);
    if (!sheet) {
      throw new Error(`Sheet not found: ${id}`);
    }
    return sheet as SheetImpl;
  }

  /** Whether a sheet is shown as a tab (`hidden` and `veryHidden` sheets are not). */
  isSheetVisible(sheetId: string): boolean {
    const sheet = this.sheets.get(sheetId);
    return sheet !== undefined && (sheet.config.visibility ?? 'visible') === 'visible';
  }

  /** The ids of the sheets shown as tabs, in workbook order. */
  getVisibleSheetIds(): string[] {
    return Array.from(this.sheets.keys()).filter((id) => this.isSheetVisible(id));
  }

  /** The ids of the sheets the user can unhide (`hidden`; a `veryHidden` sheet is never listed), in workbook order. */
  getHiddenSheetIds(): string[] {
    return Array.from(this.sheets.entries()).filter(([, sheet]) => sheet.config.visibility === 'hidden').map(([id]) => id);
  }

  /**
   * Show, hide or very-hide a sheet. The last visible sheet cannot be hidden (throws, as `deleteSheet` does for the last sheet); hiding
   * the active sheet moves the view to the next visible sheet (the one before it when it was the last). An unknown state is ignored.
   */
  setSheetVisibility(sheetId: string, visibility: SheetVisibility): void {
    const clean = sanitizeVisibility(visibility);
    const sheet = this.getSheet(sheetId);
    if (clean === undefined || sheet.getVisibility() === clean) return;
    if (clean !== 'visible' && this.isSheetVisible(sheetId) && this.getVisibleSheetIds().length <= 1) {
      throw new Error('Cannot hide the last visible sheet');
    }
    this.recordHistory();
    const order = this.getVisibleSheetIds();
    sheet.setVisibility(clean);
    if (clean !== 'visible' && this.activeSheetId === sheetId) {
      const at = order.indexOf(sheetId);
      // (hiding needs another visible sheet, so the one after or, for the last, the one before exists)
      this.activeSheetId = order[at + 1] ?? order[at - 1];
      this.events.emit('sheetChange', { sheetId: this.activeSheetId });
    }
    this.events.emit('workbookChange', { action: 'sheetVisibility', sheetId });
  }

  /** Switch the workbook's date system (see `date1904`) and recalculate: the dates in cells are serials and are not changed, the functions and formats that read them are. */
  setDate1904(on: boolean): void {
    if ((on === true) === this.date1904) return;
    this.date1904 = on === true;
    this.mirrorWorkbookProperties();
    this.recalculateAllFormulas();
    this.events.emit('workbookChange', { action: 'date1904' });
  }

  /** Hold the bytes of a kept part, by its hash (a part that is not a valid entry, or that the workbook already has, is ignored). */
  private addOpaquePart(part: OpaquePart): void {
    if (typeof part === 'object' && part !== null && isOpaqueHash(part.hash) && part.bytes instanceof Uint8Array && !this.opaqueParts.has(part.hash)) this.opaqueParts.set(part.hash, part);
  }

  /** @internal Parts a peer added to the shared document, verified against their hashes by the collaboration layer (parts are only ever added). */
  _applyRemoteOpaqueParts(parts: readonly OpaquePart[]): void {
    for (const part of parts) this.addOpaquePart(part);
    this.events.emit('workbookChange', { action: 'opaqueParts' });
  }

  /** @internal The parts a peer's replacement of the room's content left the workbook: only the ones in `hashes` stay (what was added to the shared document is verified and held again as it arrives). */
  _retainOpaqueParts(hashes: ReadonlySet<string>): void {
    for (const hash of [...this.opaqueParts.keys()]) if (!hashes.has(hash)) this.opaqueParts.delete(hash);
  }

  /** @internal Throw (a `RoomGenerationLimitError`) when the workbook is in a room that cannot be replaced once more: a file open calls it before it changes anything. */
  _assertRoomReplaceable(): void {
    if (this.collabHandle) assertRoomReplaceable(this.collabHandle.ydoc);
  }

  /**
   * @internal Before a file's content is written to the room: the drawing objects over the room's cap (`capObjectsForRoom`, `max` and `maxRaw` are parameters so the logic is tested with small ones)
   * are left out of the sheets' object lists and counted in their `objectsRest`, so this peer holds what the room will. What was left out, or nothing (also when the workbook is not shared).
   */
  _capObjectsForRoom(max: number = MAX_ROOM_OBJECTS): ObjectsLeftOut | undefined {
    if (!this.collabHandle) return undefined;
    const sheets = [...this.sheets.values()] as SheetImpl[];
    const { sheets: capped, left } = capObjectsForRoom(sheets.map((s) => ({ name: s.name, objects: s.config.objects, rest: s.config.objectsRest })), max);
    if (left.count === 0) return undefined;
    sheets.forEach((s, i) => {
      s.config.objects = capped[i].objects;
      s.config.objectsRest = capped[i].rest;
    });
    return left;
  }

  /**
   * @internal Before a file's content is written to the room: the conditional format rules over the room's cap (`capCfForRoom`, `max` and `maxRaw` are parameters so the logic is tested with small ones) are left out
   * of the sheets' rule lists (the first rules of the workbook stay, in the order of the sheets and the file), so this peer holds what the room will. What was left out, or nothing (also when the workbook is not shared).
   */
  _capCfForRoom(max: number = MAX_CF_RULES_ROOM, maxRaw: number = MAX_CF_RAW_ROOM): CfLeftOut | undefined {
    if (!this.collabHandle) return undefined;
    const sheets = [...this.sheets.values()] as SheetImpl[];
    const { rules, left } = capCfForRoom(sheets.map((s) => ({ name: s.name, rules: s.config.cfRules })), max, maxRaw);
    if (left.count === 0) return undefined;
    sheets.forEach((s, i) => {
      s.config.cfRules = rules[i];
    });
    return left;
  }

  /** @internal The parser of the engine, for the formulas of conditional format rules (which are not cells): the formula as the editor reads it, relative to a cell. */
  _parseFormula(formula: string, row: number, col: number): ParseResult {
    return this.formulaParser.parse(formula, row, col);
  }

  /** @internal The resolver of sheet names the stable trees of formulas are made and rendered with. */
  _sheetResolver(): SheetResolver {
    return this.buildSheetResolver();
  }

  /**
   * @internal A number that is different after any change that could change what a conditional format does (S17): a cell of any sheet (a calculated one too: the engine writes the result it stores), the order of
   * the rows and columns of any sheet, its rules or the heirs of its deleted corners, the sheets, the names, the date system. Built from counters and identities, nothing is allocated unless something changed: a painter
   * asks for it once for a frame (it is one pass over the sheets).
   */
  _cfValuesGeneration(): number {
    let changed = this.cfSeenEpoch !== this.cfEpoch || this.cfSeenDate !== this.date1904 || this.cfSeen.size !== this.sheets.size;
    if (!changed) {
      for (const sheet of this.sheets.values()) {
        const seen = this.cfSeen.get(sheet);
        if (seen === undefined || seen.content !== (sheet as SheetImpl).getContentVersion() || seen.rules !== sheet.config.cfRules || seen.heirs !== sheet.config.keptHeirs) {
          changed = true;
          break;
        }
      }
    }
    if (changed) {
      this.cfSeen.clear();
      for (const sheet of this.sheets.values()) this.cfSeen.set(sheet, { content: (sheet as SheetImpl).getContentVersion(), rules: sheet.config.cfRules, heirs: sheet.config.keptHeirs });
      this.cfSeenEpoch = this.cfEpoch;
      this.cfSeenDate = this.date1904;
      this.cfGeneration++;
    }
    return this.cfGeneration;
  }

  /**
   * The painter of the conditional formats of a sheet (S17; see `cf-eval.ts`): asked once for each cell shown, it says what to paint over the cell's own look. It reads the workbook and never changes it: nothing is
   * written, marked in the graph or emitted.
   */
  getCfPainter(sheetId?: string, options: CfPainterOptions = {}): CfPainter {
    const sheet = this.getSheet(sheetId);
    const host: CfHost = {
      sheet,
      generation: () => this._cfValuesGeneration(),
      epoch: () => this.cfEpoch,
      dateSystem: () => (this.date1904 ? 1904 : 1900),
      runner: () => this.cfRunner(sheet.id),
      isVolatile: (ast) => this.cfFormulaVolatile(sheet.id, ast),
    };
    return createCfPainter(host, options);
  }

  /**
   * The checker of the data validations of a sheet (S18; see `dv-check.ts`): it judges what is entered into a cell and says what a list offers. It reads the workbook and never changes it (nothing is written, marked in the
   * graph or emitted); its formulas run in the read-only rule context of the conditional formats, with the same bounds on what a run may produce.
   */
  getDvChecker(sheetId?: string, limits?: Partial<DvLimits>): DvChecker {
    const sheet = this.getSheet(sheetId);
    return createDvChecker({ sheet, runner: () => this.dvRunner(sheet.id), dateSystem: () => (this.date1904 ? 1904 : 1900) }, limits);
  }

  /** The cell a custom formula is run for reads as the entry being judged (set only while that run lasts). */
  private dvOverride: { sheetId: string; row: number; col: number; value: unknown } | undefined;

  private dvRunner(sheetId: string): DvRunner {
    const base = this.cfRunner(sheetId);
    return {
      ...base,
      runWith: (node, row, col, value) => {
        this.dvOverride = { sheetId, row, col, value };
        try {
          return base.run(node, row, col);
        } finally {
          this.dvOverride = undefined;
        }
      },
    };
  }

  /**
   * @internal The value of a conditional format rule's formula (a tree in stable ids, relative to the anchor `anchorRow`, `anchorCol`) for the cell (`row`, `col`) of a sheet: the engine's, with the cell as the
   * current one. Never writes a cell, marks the graph or emits an event; an error, a `#REF!` (a reference to a line that was deleted) and anything the engine throws are error values.
   */
  evaluateCfFormula(sheetId: string, ast: StableFormulaNode, anchorRow: number, anchorCol: number, row: number, col: number): unknown {
    const runner = this.cfRunner(sheetId);
    const node = runner.compile(ast, anchorRow, anchorCol);
    return node === undefined ? '#REF!' : runner.run(node, row, col);
  }

  /** A runner of the formulas of the rules of a sheet: one context for all the cells (its cursor is moved), made for the names and the sheets as they are now. */
  private cfRunner(sheetId: string): CfRunner {
    const sheet = this.getSheet(sheetId);
    const resolver = this.buildSheetResolver();
    const cursor = { row: 0, col: 0 };
    // (the evaluator asks for the room of every text and array a call of any function, `&` and an element-wise operator would make beyond its largest argument, before it makes it: a run has `MAX_CF_RUN_OUTPUT`
    // units of it, and the one that asks for more fails as #NUM! with nothing allocated for it, and is told to the painter, which stops running the rule. What a function reads from a cell is not charged:
    // it exists already. A chain pays at every link, so what a link reads is never more than the cells and the room allowed)
    let room = MAX_CF_RUN_OUTPUT;
    let over = false;
    const context = {
      ...this.makeEvaluationContext(sheetId, cursor, true),
      reserveOutput: (units: number): void => {
        if (units > room) {
          over = true;
          throw new Error('#NUM!');
        }
        room -= units;
      },
    };
    return {
      compile: (ast, anchorRow, anchorCol) => {
        try {
          const numeric = fromStableAst(ast, resolver, sheet, anchorRow, anchorCol);
          return this.names.size > 0 ? expandNames(numeric, sheet.id, this.nameContext(resolver)) : numeric;
        } catch {
          // (a reference to a line that was deleted, or to a name whose reference is: the rule has nothing to read)
          return undefined;
        }
      },
      run: (node, row, col) => {
        cursor.row = row;
        cursor.col = col;
        room = MAX_CF_RUN_OUTPUT;
        over = false;
        try {
          return this.formulaParser.evaluate(node as ParsedFormulaNode, context, row, col);
        } catch (error) {
          // (the engine throws its error values as `#NAME? ...`: the first word; anything else it throws is a #VALUE!)
          const token = String(Object(error).message).split(' ')[0];
          return CF_ERROR_VALUES.has(token) ? token : '#VALUE!';
        }
      },
      overRoom: () => over,
    };
  }

  /** Whether the formula of a rule (or a name it uses) calls a function whose result differs by nature from one calculation to the next (RAND, NOW, INDIRECT). */
  private cfFormulaVolatile(sheetId: string, ast: StableFormulaNode): boolean {
    let volatile = formulaIsValueVolatile(ast);
    if (!volatile) this.forEachUsedName(ast, this.getSheet(sheetId).id, (inner) => void (volatile = volatile || formulaIsValueVolatile(inner)));
    return volatile;
  }

  /**
   * Set the conditional format rules of a sheet (S17; `undefined` or an empty list clears them), each rebuilt (`sanitizeCfRules`: what is not a valid rule, a repeated id and what is over the caps of a sheet is left
   * out). Not an edit of the document: no history step and no undo, as the rules are not editable in the editor, only replaced whole (a file open, a host). In a shared workbook the rules are written to the room
   * (a key each; the keys of rules that are gone are removed) outside the undo stack, and the schema version is stamped first, in the same transaction. Returns how many rules the sheet holds now.
   */
  setConditionalFormats(sheetId: string, rules: readonly CfRule[] | undefined): number {
    const sheet = this.sheets.get(sheetId) as SheetImpl | undefined;
    if (!sheet) return 0;
    let clean = sanitizeCfRules(rules);
    sheet.setConditionalFormats(clean);
    if (this.collabHandle && !this.isApplyingRemoteChange) {
      // (the room carries no more than its caps, and every peer reads no more: what this peer holds is what a peer reads, the sheets in order, so a host that sets more than fits does not diverge from the room)
      this._capCfForRoom();
      clean = sheet.config.cfRules === undefined ? undefined : [...sheet.config.cfRules];
      const ydoc = this.collabHandle.ydoc;
      const ySheet = getWorkbookYTypes(ydoc).sheets.get(sheetId);
      if (ySheet) {
        ydoc.transact(() => {
          stampSchemaVersion(ydoc);
          const types = getSheetYTypes(ySheet);
          // (a peer finds the lines of a range, and of a reference in a formula, by their ids in the order maps: a line nobody has written yet gets its id there with the rule)
          for (const rule of clean ?? []) {
            for (const r of rule.ranges) {
              for (const [id, index, order] of [[r.startRowId, sheet.getRowIndex(r.startRowId), types.rowOrder], [r.endRowId, sheet.getRowIndex(r.endRowId), types.rowOrder], [r.startColId, sheet.getColIndex(r.startColId), types.colOrder], [r.endColId, sheet.getColIndex(r.endColId), types.colOrder]] as const) {
                if (index !== undefined && order.get(id) !== index) order.set(id, index);
              }
            }
            for (const f of cfFormulasOf(rule)) if (f.ast !== undefined) this.mirrorReferencedIds(sheetId, f.ast);
          }
          syncSheetCf(types.meta, clean ?? []);
        }, CF_ORIGIN);
      }
    }
    this.events.emit('workbookChange', { action: 'conditionalFormats', sheetId });
    return clean?.length ?? 0;
  }

  /**
   * @internal Before a file's content is written to the room: the data validation rules over the room's cap (`capDvForRoom`, `max` is a parameter so the logic is tested with a small one) are left out of the sheets' rule
   * lists (the first rules of the workbook stay, in the order of the sheets and the file), so this peer holds what the room will. What was left out, or nothing (also when the workbook is not shared).
   */
  _capDvForRoom(max: number = MAX_DV_RULES_ROOM): DvLeftOut | undefined {
    if (!this.collabHandle) return undefined;
    const sheets = [...this.sheets.values()] as SheetImpl[];
    const { rules, left } = capDvForRoom(sheets.map((s) => ({ name: s.name, rules: s.config.dvRules })), max);
    if (left.count === 0) return undefined;
    sheets.forEach((s, i) => {
      s.config.dvRules = rules[i];
    });
    return left;
  }

  /**
   * Set the data validation rules of a sheet and the attributes of its `dataValidations` element (S18; `undefined` or an empty list clears the rules), each rule rebuilt (`sanitizeDvRules`: what is not a valid rule, a
   * repeated id and what is over the caps of a sheet is left out). Not an edit of the document: no history step and no undo, as the rules are not editable in the editor, only replaced whole (a file open, a host). In a shared
   * workbook the rules are written to the room (a key each; the keys of rules that are gone are removed) outside the undo stack, and the schema version is stamped first, in the same transaction. Returns how many rules the
   * sheet holds now.
   */
  setDataValidations(sheetId: string, rules: readonly DvRule[] | undefined, settings?: DvSettings): number {
    const sheet = this.sheets.get(sheetId) as SheetImpl | undefined;
    if (!sheet) return 0;
    let clean = sanitizeDvRules(rules);
    sheet.setDataValidations(clean, sanitizeDvSettings(settings));
    if (this.collabHandle && !this.isApplyingRemoteChange) {
      // (the room carries no more than its caps, and every peer reads no more: what this peer holds is what a peer reads, the sheets in order, so a host that sets more than fits does not diverge from the room)
      this._capDvForRoom();
      clean = sheet.config.dvRules === undefined ? undefined : [...sheet.config.dvRules];
      const ydoc = this.collabHandle.ydoc;
      const ySheet = getWorkbookYTypes(ydoc).sheets.get(sheetId);
      if (ySheet) {
        ydoc.transact(() => {
          stampSchemaVersion(ydoc);
          const types = getSheetYTypes(ySheet);
          // (a peer finds the lines of a range, and of a reference in a formula, by their ids in the order maps: a line nobody has written yet gets its id there with the rule)
          for (const rule of clean ?? []) {
            for (const r of rule.ranges) {
              for (const [id, index, order] of [[r.startRowId, sheet.getRowIndex(r.startRowId), types.rowOrder], [r.endRowId, sheet.getRowIndex(r.endRowId), types.rowOrder], [r.startColId, sheet.getColIndex(r.startColId), types.colOrder], [r.endColId, sheet.getColIndex(r.endColId), types.colOrder]] as const) {
                if (index !== undefined && order.get(id) !== index) order.set(id, index);
              }
            }
            for (const f of dvFormulasOf(rule)) if (f.ast !== undefined) this.mirrorReferencedIds(sheetId, f.ast);
          }
          syncSheetDv(types.meta, clean ?? [], sheet.config.dvSettings);
        }, DV_ORIGIN);
      }
    }
    this.events.emit('workbookChange', { action: 'dataValidations', sheetId });
    return clean?.length ?? 0;
  }

  /**
   * @internal A file was loaded into this workbook (`setData`, an import): when the workbook is in a room the room's whole content becomes the loaded workbook, for every
   * peer (S15, the ruling that kept content reaches peers when a file is opened in a room): the sheets with their ids, cells, names, notes and kept content together, in
   * one transaction, through the same channel as the rest of the document. Not an undo step (the undo stack of this peer is cleared, as `setData` cleared it). Nothing when not shared.
   * The room's caps on kept parts are authoritative here (`capPartsForRoom`): a part over them is not written, whatever the import limits were, and what was left out is returned
   * for the open's report (the graph still names it, and a peer's export says it was left out of the shared workbook).
   */
  _mirrorLoadToRoom(): PartsLeftOut | undefined {
    const handle = this.collabHandle;
    if (!handle) return undefined;
    const data = this.getData();
    const { carried, left } = capPartsForRoom(data.opaqueParts ?? [], new Map((this.opaque?.parts ?? []).map((p) => [p.hash, p.name])));
    replaceYDocFromData(handle.ydoc, left.count > 0 ? { ...data, opaqueParts: carried } : data, SEED_ORIGIN);
    handle.undoManager.clear();
    return left.count > 0 ? left : undefined;
  }

  /**
   * What the workbook keeps as written, for the editor's indicator (S15): the workbook's own (external links, pivot caches, custom XML, protection
   * flags) and each sheet's (drawings, tables, page setup, extensions, page breaks...), and the lines the export tells about content that did not follow the
   * rows and columns of its sheet (`xlsx.package.keptAnchor`). Nothing here is editable: it is written back as it was, with its ranges where the rows and columns are now.
   */
  getPreservedContent(): PreservedContent {
    // (the canvas asks on every render: the answer is kept while nothing that it is made of has changed: the sheets, their rows and columns (the structure, and the heirs of the
    // corners a delete took away), the kept graph, the parts. An edit of a cell changes none of them: the kept ranges are resolved from the order of the lines, not the cells)
    const key = `${this.keptGeneration}|${this.opaqueParts.size}|${[...this.sheets.values()].map((s) => `${s.id}:${s.name}:${(s as SheetImpl).getStructureVersion()}:${heirsStamp(s.config.keptHeirs)}`).join(',')}`;
    if (this.keptCache?.key !== key) this.keptCache = { key, content: this.preservedContent() };
    return this.keptCache.content;
  }

  private keptGeneration = 0;
  private keptCache: { key: string; content: PreservedContent } | undefined;

  private preservedContent(): PreservedContent {
    const sheets: PreservedContent['sheets'] = [];
    const kept = resolveKept(this);
    const lines = (id: string | undefined): string[] => kept.notes.filter((n) => n.sheetId === id).map(keptAnchorLine);
    for (const sheet of this.sheets.values()) {
      const items = sheet.config.opaque === undefined ? [] : sheetItems(sheet.config.opaque, sheet.config.objects === undefined ? undefined : { list: sheet.config.objects, rest: sheet.config.objectsRest });
      // (a sheet that only remembers its `sheetId` keeps nothing to list)
      if (items.length > 0) {
        const told = lines(sheet.id);
        sheets.push({ sheetId: sheet.id, name: sheet.name, items, keptInPlace: told.length > 0, told });
      }
    }
    let bytes = 0;
    for (const part of this.opaqueParts.values()) bytes += part.bytes.byteLength;
    return { workbook: this.opaque ? workbookItems(this.opaque) : [], sheets, parts: this.opaque?.parts.length ?? 0, bytes, told: lines(undefined) };
  }

  /** @internal Set the places that hold ranges in the kept parts, found when the file was read (`anchorSheets`). */
  setPartAnchors(list: readonly OpaquePartAnchors[]): void {
    if (this.opaque === undefined) return;
    const { partAnchors: _old, ...rest } = this.opaque;
    this.opaque = list.length > 0 ? { ...rest, partAnchors: [...list] } : rest;
    this.keptGeneration++;
  }

  /** @internal Record what the reader found of the objects of the drawings (`RecordedDrawing`), when the file was read: the export writes a drawing's corners only over spans that are these. */
  setDrawingSpans(list: readonly RecordedDrawing[]): void {
    if (this.opaque === undefined) return;
    const { drawingSpans: _old, ...rest } = this.opaque;
    this.opaque = list.length > 0 ? { ...rest, drawingSpans: [...list] } : rest;
    this.keptGeneration++;
  }

  /** Store the calculation settings (validated; `undefined` clears them). The editor does not apply them. */
  setCalcSettings(settings: CalcSettings | undefined): void {
    const clean = sanitizeCalcSettings(settings);
    if (sameCalcSettings(clean, this.calcSettings)) return;
    this.calcSettings = clean;
    this.mirrorWorkbookProperties();
    this.events.emit('workbookChange', { action: 'calcSettings' });
  }

  // ============================================
  // Defined names
  // ============================================

  /**
   * Every defined name (names, print areas and titles): the workbook's by name, then each sheet's in sheet order. `refersTo` is the text
   * the name refers to as it stands now (sheet names as the workbook shows them).
   */
  getDefinedNames(): DefinedName[] {
    return this.sortedNames().map((entry) => this.viewOf(entry));
  }

  /** The name `name` has in the given scope (`undefined`: the workbook), any case; undefined when there is none. */
  getDefinedName(name: string, scopeSheetId?: string): DefinedName | undefined {
    const entry = this.names.get(name, scopeSheetId);
    return entry && this.viewOf(entry);
  }

  /** The name a formula on `sheetId` means by `name` (the sheet's own wins over the workbook's), or undefined. */
  resolveDefinedName(name: string, sheetId?: string): DefinedName | undefined {
    const entry = this.names.resolve(name, sheetId ?? this.activeSheetId);
    return entry && this.viewOf(entry);
  }

  /**
   * Adds a name. `refersTo` is a reference (`Sheet1!$A$1:$B$3`, `$A$1` on the active sheet, or on the sheet the name is local to), a
   * constant (`0.05`, `"text"`, `{1,2,3}`) or a formula (`Sheet1!$A$1*2`, `SUM(Sheet1!$A:$A)`, `OtherName`); a leading `=` is allowed.
   * Throws a `DefinedNameError` (invalid or reserved name, a name already in the scope, a definition the editor cannot read, an unknown
   * sheet, too many names) and changes nothing then. One undo step.
   */
  addDefinedName(input: NewDefinedName): DefinedName {
    assertValidName(input.name);
    this.assertNameScope(input.scope);
    if (this.names.has(input.name, input.scope)) throw new DefinedNameError('duplicate', `A name "${input.name}" already exists${input.scope === undefined ? '' : ' on this sheet'}.`);
    if (!hasRoomForName(this.names)) throw new DefinedNameError('limit', `A workbook holds at most ${MAX_DEFINED_NAMES} names.`);
    const entry = this.typedEntry({ name: input.name, scope: input.scope, refersTo: input.refersTo, hidden: input.hidden, comment: input.comment });
    this.recordHistory();
    this.names.set(entry);
    this.afterNamesChanged([entry], []);
    return this.viewOf(entry);
  }

  /**
   * Changes a name: its name (formulas that use it follow: Excel's rename), what it refers to, whether it is hidden, its comment. The
   * scope cannot change (delete the name and add it again). Throws a `DefinedNameError` and changes nothing when the name is not there or
   * the change is not valid. The built-in names (print area and titles) keep their name. One undo step.
   */
  updateDefinedName(name: string, scopeSheetId: string | undefined, patch: DefinedNamePatch): DefinedName {
    const old = this.names.get(name, scopeSheetId);
    if (!old) throw new DefinedNameError('notFound', `There is no name "${name}".`);
    const next = patch.name ?? old.name;
    const renamed = next !== old.name;
    if (renamed) {
      if (isKeptBuiltin(old.name)) {
        throw new DefinedNameError('invalid', 'A built-in name cannot be renamed.');
      }
      assertValidName(next);
      const clash = this.names.get(next, old.scope);
      if (clash && clash !== old) throw new DefinedNameError('duplicate', `A name "${next}" already exists${old.scope === undefined ? '' : ' on this sheet'}.`);
    }
    const entry = this.typedEntry({
      name: next,
      scope: old.scope,
      refersTo: patch.refersTo ?? this.refersToOf(old),
      hidden: 'hidden' in patch ? patch.hidden : old.hidden,
      comment: 'comment' in patch ? patch.comment : old.comment,
    }, patch.refersTo === undefined ? old : undefined);
    this.recordHistory();
    const removed: string[] = [];
    if (renamed && foldDefinedName(old.name) !== foldDefinedName(next)) {
      this.renameNameInFormulas(old, next);
      this.names.delete(old.name, old.scope);
      removed.push(nameKey(old.name, old.scope));
    } else if (renamed) this.names.delete(old.name, old.scope);
    this.names.set(entry);
    this.afterNamesChanged([entry], removed);
    return this.viewOf(entry);
  }

  /** Deletes a name (a formula that used it shows `#NAME?`). Throws a `DefinedNameError` when it is not there. One undo step. */
  deleteDefinedName(name: string, scopeSheetId?: string): void {
    const old = this.names.get(name, scopeSheetId);
    if (!old) throw new DefinedNameError('notFound', `There is no name "${name}".`);
    this.recordHistory();
    this.names.delete(old.name, old.scope);
    this.afterNamesChanged([], [nameKey(old.name, old.scope)]);
  }

  /**
   * The name (as typed) whose definition is exactly this block of the sheet: a single cell or a range written as a reference (not a formula, not a
   * whole column or row), on `sheetId` (default: the active sheet), that a formula there reads by that name (not hidden, not a built-in, and not
   * hidden behind a sheet-local name of the same name). The first by list order when several names mean the block. Undefined when none does.
   */
  getNameForRange(range: Range, sheetId?: string): string | undefined {
    if (this.names.size === 0) return undefined;
    const sheet = this.getSheet(sheetId);
    const [r1, r2] = [Math.min(range.startRow, range.endRow), Math.max(range.startRow, range.endRow)];
    const [c1, c2] = [Math.min(range.startCol, range.endCol), Math.max(range.startCol, range.endCol)];
    let best: NameEntry | undefined;
    // (the first by list order: the workbook's names before the sheet's, each by name)
    const before = (a: NameEntry, b: NameEntry): boolean =>
      (a.scope === undefined) !== (b.scope === undefined) ? a.scope === undefined : foldDefinedName(a.name) < foldDefinedName(b.name);
    for (const entry of this.names.values()) {
      const ast = entry.ast;
      if (!ast || entry.hidden || isKeptBuiltin(entry.name) || (best && !before(entry, best))) continue;
      if (entry.scope !== undefined && entry.scope !== sheet.id) continue;
      const refs = ast.type === 'cell' && ast.cellRef ? [ast.cellRef, ast.cellRef] : ast.type === 'range' && ast.rangeRef && !ast.rangeRef.whole ? [ast.rangeRef.start, ast.rangeRef.end] : undefined;
      if (!refs || refs[0].sheetName === undefined || this.getSheetIdByName(refs[0].sheetName) !== sheet.id) continue;
      if (this.names.resolve(entry.name, sheet.id) !== entry) continue;
      const rows = refs.map((ref) => sheet.getRowIndex(ref.rowId));
      const cols = refs.map((ref) => sheet.getColIndex(ref.colId));
      if (rows.includes(undefined) || cols.includes(undefined)) continue;
      const [a, b] = [rows as number[], cols as number[]];
      if (Math.min(...a) === r1 && Math.max(...a) === r2 && Math.min(...b) === c1 && Math.max(...b) === c2) best = entry;
    }
    return best?.name;
  }

  /** The print area of a sheet (`Sheet1!$A$1:$D$20`), or undefined. */
  getPrintArea(sheetId: string): string | undefined {
    const entry = this.names.get(PRINT_AREA_NAME, sheetId);
    return entry && this.refersToOf(entry);
  }

  /** Sets the print area of a sheet (a range reference such as `Sheet1!$A$1:$D$20`, or several separated by commas); `undefined` clears it. */
  setPrintArea(sheetId: string, refersTo: string | undefined): void {
    this.setBuiltinName(PRINT_AREA_NAME, sheetId, refersTo);
  }

  /** The rows and columns repeated on every printed page (`Sheet1!$1:$2`, `Sheet1!$A:$A`, or both separated by a comma), or undefined. */
  getPrintTitles(sheetId: string): string | undefined {
    const entry = this.names.get(PRINT_TITLES_NAME, sheetId);
    return entry && this.refersToOf(entry);
  }

  setPrintTitles(sheetId: string, refersTo: string | undefined): void {
    this.setBuiltinName(PRINT_TITLES_NAME, sheetId, refersTo);
  }

  private setBuiltinName(name: string, sheetId: string, refersTo: string | undefined): void {
    this.assertNameScope(sheetId);
    const old = this.names.get(name, sheetId);
    if (refersTo === undefined) {
      if (!old) return;
      this.recordHistory();
      this.names.delete(name, sheetId);
      this.afterNamesChanged([], [nameKey(name, sheetId)]);
      return;
    }
    const entry = this.typedEntry({ name, scope: sheetId, refersTo, hidden: old?.hidden, comment: old?.comment });
    this.recordHistory();
    this.names.set(entry);
    this.afterNamesChanged([entry], []);
  }

  private assertNameScope(scope: string | undefined): void {
    if (scope !== undefined && !this.sheets.has(scope)) throw new DefinedNameError('scope', 'The sheet this name is local to does not exist.');
  }

  /** The sheet a name's references are made on when they name none: the sheet it is local to, else the first. */
  private homeSheetOf(scope: string | undefined): SheetImpl {
    return (scope === undefined ? undefined : (this.sheets.get(scope) as SheetImpl | undefined)) ?? (this.sheets.values().next().value as SheetImpl);
  }

  /** The entries in list order (see `DefinedNameTable.sorted`). */
  private sortedNames(): NameEntry[] {
    return this.names.sorted(Array.from(this.sheets.keys()));
  }

  /** What a name refers to, as the workbook shows it now (rendered from the definition when the engine can read it). */
  private refersToOf(entry: NameEntry): string {
    if (!entry.ast) return entry.refersTo;
    return nameText(renderStableAst(entry.ast, this.buildSheetResolver(), this.homeSheetOf(entry.scope)));
  }

  private dataOf(entry: NameEntry): DefinedNameData {
    const out: DefinedNameData = { name: entry.name, refersTo: this.refersToOf(entry) };
    if (entry.scope !== undefined) out.scope = entry.scope;
    if (entry.hidden) out.hidden = true;
    if (entry.comment !== undefined) out.comment = entry.comment;
    return out;
  }

  private viewOf(entry: NameEntry): DefinedName {
    return { ...this.dataOf(entry), evaluable: entry.ast !== undefined && this.functionsAreKnown(entry.ast) };
  }

  private functionsAreKnown(ast: StableFormulaNode): boolean {
    const known = getRegisteredFunctionNames();
    let all = true;
    walkStableAst(ast, (node) => {
      if (node.type === 'function' && !known.has(node.functionName as string)) all = false;
    });
    return all;
  }

  /**
   * An entry for data a person typed: the definition must be readable by the engine (else a `DefinedNameError`), a reference without a
   * sheet is on the sheet the name is local to (the active sheet for a workbook name). `keep`: the entry whose definition is unchanged.
   */
  private typedEntry(data: { name: string; scope?: string; refersTo: string; hidden?: boolean; comment?: string }, keep?: NameEntry): NameEntry {
    const text = data.refersTo.trim().replace(/^=\s*/, '');
    if (text.length === 0) throw new DefinedNameError('refersTo', 'Enter what the name refers to.');
    if (text.length > DEFINED_NAME_MAX_REFERS_TO) throw new DefinedNameError('refersTo', `A definition has at most ${DEFINED_NAME_MAX_REFERS_TO} characters.`);
    // (the name and the scope were checked by the caller, the definition above: nothing is left for the check to refuse)
    const clean = sanitizeNameData({ ...data, refersTo: text }) as DefinedNameData;
    if (keep) return { ...clean, ast: keep.ast, refersTo: keep.refersTo };
    const home = data.scope === undefined ? (this.getSheet() as SheetImpl) : this.homeSheetOf(data.scope);
    const entry = this.entryFrom(clean, home, true);
    if (!entry.ast) {
      const parsed = parseDefinition(this.formulaParser, text);
      if (parsed !== undefined && hasRelativeReference(parsed)) {
        throw new DefinedNameError('refersTo', 'A relative reference (A1) in a name depends on the active cell, which the editor does not apply. Use an absolute reference such as Sheet1!$A$1.');
      }
      throw new DefinedNameError('refersTo', 'The editor cannot read this definition. Use a reference such as Sheet1!$A$1:$B$3, a constant or a formula.');
    }
    return entry;
  }

  /**
   * The entry for checked data: the definition read as an AST (kept as text only when the engine cannot read it). A sheet the definition names
   * that is not in the workbook: refused when `typed` (a person types it: there is no such sheet), else the reference is `#REF!` (a file, a peer
   * or saved data: the peers of a shared workbook that renamed the sheet and added a name that used its old name at the same time all derive the
   * same `#REF!`, in either order of arrival, since this is a function of the text and the sheets as they are).
   */
  private entryFrom(clean: DefinedNameData, home: SheetImpl, typed = false): NameEntry {
    let ast = buildNameAst(this.formulaParser, clean.refersTo, this.buildSheetResolver(), home, isKeptBuiltin(clean.name));
    const entry: NameEntry = { ...clean };
    if (ast) {
      const found = refsToMissingSheets(ast, (name) => this.getSheetIdByName(name) !== undefined);
      if (typed && found.first !== undefined) throw new DefinedNameError('refersTo', `There is no sheet named "${found.first.slice(0, 64)}".`);
      ast = found.ast;
      entry.ast = ast;
      entry.refersTo = nameText(renderStableAst(ast, this.buildSheetResolver(), home));
    }
    return entry;
  }

  /** Loads the names of a document, a peer or a file: each is checked, one whose scope is not a sheet here or that repeats a name in its scope is left out, and the total is bounded. */
  private loadNames(data: unknown): void {
    this.names.clear();
    if (!Array.isArray(data)) return;
    let budget = MAX_NAME_TEXT_TOTAL;
    const looked = Math.min(data.length, 4 * MAX_DEFINED_NAMES);
    for (let i = 0; i < looked && this.names.size < MAX_DEFINED_NAMES; i++) {
      const clean = sanitizeNameData(data[i]);
      if (!clean || (clean.scope !== undefined && !this.sheets.has(clean.scope)) || this.names.has(clean.name, clean.scope)) continue;
      budget -= clean.refersTo.length;
      if (budget < 0) break;
      this.names.set(this.entryFrom(clean, this.homeSheetOf(clean.scope)));
    }
  }

  /** Renders every definition again (rows were inserted or deleted, a sheet was renamed, an undo came): returns the entries whose text changed. */
  private refreshNameTexts(): NameEntry[] {
    const changed: NameEntry[] = [];
    for (const entry of Array.from(this.names.values())) {
      if (!entry.ast) continue;
      const refersTo = this.refersToOf(entry);
      if (refersTo === entry.refersTo) continue;
      const next = { ...entry, refersTo };
      this.names.set(next);
      changed.push(next);
    }
    return changed;
  }

  /** What happens after any change of the names: the peers get it (with the formulas that follow, in one step), the formulas that use names are bound again, and everything is recalculated. */
  private afterNamesChanged(changed: readonly NameEntry[], removed: readonly string[]): void {
    const run = (): void => {
      this.mirrorNames(changed, removed);
      this.bindNameDependents();
      this.recalculateAllFormulas();
    };
    if (this.collabHandle && !this.isApplyingRemoteChange) this.collabHandle.ydoc.transact(run);
    else run();
    this.events.emit('workbookChange', { action: 'names' });
  }

  /** The names a deleted sheet takes with it and the ones that now refer to `#REF!` (`order`: the sheet names before the delete); returns the entries that changed (for the peers). */
  private dropNamesOfDeletedSheet(sheetId: string, sheetName: string, order: string[]): NameEntry[] {
    const changed: NameEntry[] = [];
    for (const entry of Array.from(this.names.values())) {
      if (entry.scope === sheetId) {
        this.names.delete(entry.name, entry.scope);
        continue;
      }
      if (!entry.ast) continue;
      // a 3D span that has the sheet as an endpoint shrinks inward, as it does in a formula
      const shrunk = cloneStableAst(entry.ast);
      shrinkThreeDSpansForDelete(shrunk, sheetName, order);
      const ast = deleteSheetRefsInAst(shrunk, sheetName);
      const next = { ...entry, ast };
      const refersTo = this.refersToOf(next);
      if (refersTo === entry.refersTo) continue;
      next.refersTo = refersTo;
      this.names.set(next);
      changed.push(next);
    }
    return changed;
  }

  /** Formulas that use `entry` by name follow its rename (Excel's behaviour), as do the other names' definitions. */
  private renameNameInFormulas(entry: NameEntry, to: string): void {
    const ctx = this.nameContext(this.buildSheetResolver());
    const rewrite = (ast: StableFormulaNode, sheetId: string | undefined): StableFormulaNode | undefined => {
      let hit = false;
      walkStableAst(ast, (n) => {
        if (n.type === 'variable' && lookupName(n, sheetId, ctx) === entry) hit = true;
      });
      if (!hit) return undefined;
      const copy = cloneStableAst(ast);
      walkStableAst(copy, (n) => {
        if (n.type === 'variable' && lookupName(n, sheetId, ctx) === entry) n.value = to;
      });
      return copy;
    };
    for (const sheetId of this.formulaSheetIds) {
      const sheet = this.sheets.get(sheetId) as SheetImpl;
      for (const [row, col, cell] of sheet.entries()) {
        const ast = cell.formulaAst && !cell.cachedOnly ? rewrite(cell.formulaAst, sheetId) : undefined;
        if (ast) sheet.setCell(row, col, { formulaAst: ast });
      }
    }
    for (const other of Array.from(this.names.values())) {
      const ast = other !== entry && other.ast ? rewrite(other.ast, other.scope) : undefined;
      if (ast) this.names.set({ ...other, ast });
    }
  }

  /** What an evaluation needs to replace the names of a formula. */
  private nameContext(resolver: SheetResolver): NameExpansionContext {
    return {
      table: this.names,
      sheetIdOf: (name) => this.getSheetIdByName(name),
      numeric: (entry) => fromStableAst(entry.ast as StableFormulaNode, resolver, this.homeSheetOf(entry.scope), 0, 0),
    };
  }

  /**
   * The graph entry of a formula: what it reads (the stable ids of its references, and of every name it uses, the names they use...) and
   * whether it must be recalculated on every pass (a volatile function or a 3D reference in it or in a name it uses).
   */
  private formulaDependencies(ast: StableFormulaNode, sheetId: string): { deps: FormulaDependencies; volatile: boolean } {
    const deps = collectStableDependencies(ast);
    let volatile = formulaIsVolatile(ast);
    this.forEachUsedName(ast, sheetId, (inner) => {
      const cells = collectStableDependencies(inner);
      for (const cell of cells.cells) deps.cells.add(cell);
      deps.ranges.push(...cells.ranges);
      volatile = volatile || formulaIsVolatile(inner);
    });
    return { deps, volatile };
  }

  /** Calls `fn` with the formula of every name (with a formula) that `ast` uses, once each, the names those use too (bounded by MAX_NAME_EXPANSIONS). */
  private forEachUsedName(ast: StableFormulaNode, sheetId: string, fn: (nameAst: StableFormulaNode) => void): void {
    if (this.names.size === 0) return;
    const ctx = this.nameContext(this.buildSheetResolver());
    const seen = new Set<string>();
    const visit = (node: StableFormulaNode): void => {
      walkStableAst(node, (n) => {
        if (n.type !== 'variable' || seen.size >= MAX_NAME_EXPANSIONS) return;
        const found = lookupName(n, sheetId, ctx);
        if (found === undefined || found === 'ref' || found.ast === undefined) return;
        const key = nameKey(found.name, found.scope);
        if (seen.has(key)) return;
        seen.add(key);
        fn(found.ast);
        visit(found.ast);
      });
    };
    visit(ast);
  }

  /** After a name was added, changed or removed: every formula that uses a name is registered in the graph again with the cells the name now stands for. */
  private bindNameDependents(): void {
    for (const sheetId of this.formulaSheetIds) {
      const sheet = this.sheets.get(sheetId) as SheetImpl;
      for (const [row, col, cell] of sheet.entries()) {
        if (!cell.formulaAst || cell.cachedOnly) continue;
        let uses = false;
        walkStableAst(cell.formulaAst, (n) => {
          if (n.type === 'variable') uses = true;
        });
        if (!uses) continue;
        const { deps, volatile } = this.formulaDependencies(cell.formulaAst, sheetId);
        this.formulaGraph.addFormula(this.graphKey(sheetId, row, col), cell.formula as string, deps, volatile);
      }
    }
  }

  setActiveSheet(sheetId: string): void {
    if (!this.sheets.has(sheetId)) {
      throw new Error(`Sheet not found: ${sheetId}`);
    }
    this.activeSheetId = sheetId;
    // No mirror: which sheet a user is viewing is per-user view state.
    this.events.emit('sheetChange', { sheetId });
  }

  renameSheet(sheetId: string, newName: string): void {
    const sheet = this.getSheet(sheetId);
    const oldName = sheet.name;
    if (sheet.rawName === newName) return;
    // (another sheet's name, as it is shown, in any case is refused; a change of case of the sheet's own name is a rename)
    const folded = foldSheetName(newName);
    for (const other of this.sheets.values()) {
      if (other.id !== sheetId && foldSheetName(other.name) === folded) throw new Error(`Sheet name already in use: ${newName}`);
    }
    sheet.rawName = newName;
    // The renamed sheet may have held a name another sheet was suffixed for (and gets it): those names change too
    const renames = this.normaliseSheetNames();
    renames.set(foldSheetName(oldName), newName);
    // Rewrite cross-sheet references so they follow the rename instead of
    // breaking to #REF!, then recompute the affected formulas.
    const namesChanged = this.rewriteSheetNamesInFormulas(renames);
    this.mirrorSheetRename(sheetId, newName, namesChanged);
    this.flushPendingCf();
    this.recalculateAllFormulas();
    this.events.emit('sheetRename', { sheetId, oldName, newName });
  }

  /**
   * The names formulas and tabs use, recomputed from the names as typed (`rawName`) and the sheet order: the first sheet of the order keeps
   * its name, a later one whose name an earlier one already has (any case) gets ` (2)`, ` (3)`, ... A pure function of the shared state
   * (the Y.Doc holds only the typed names and the order), so every peer derives the same names after every change; a repair is never
   * written back. Called by everything that can change the names or the order: add, rename, delete, load, undo/redo and the remote reload.
   * Returns the names that changed (folded old name to new name), for the formula rewrite of a local change.
   */
  private normaliseSheetNames(): Map<string, string> {
    const claimed = new SheetNames();
    const changed = new Map<string, string>();
    for (const entry of this.sheets.values()) {
      const sheet = entry as SheetImpl;
      const name = claimed.claim(sheet.rawName);
      if (name !== sheet.name) changed.set(foldSheetName(sheet.name), name);
      sheet.name = name;
    }
    this.claimedNames = claimed;
    return changed;
  }

  /** Sheet names in workbook order (the order a 3D reference spans). */
  getSheetNames(): string[] {
    return Array.from(this.sheets.values(), (sheet) => sheet.name);
  }

  getSheetIdByName(sheetName: string): string | undefined {
    for (const [id, sheet] of this.sheets.entries()) {
      if (sheet.name === sheetName) {
        return id;
      }
    }
    // Sheet names are case-insensitive (Excel): `sheet2!A1` points at `Sheet2` when no sheet is named exactly so
    const folded = foldSheetName(sheetName);
    for (const [id, sheet] of this.sheets.entries()) {
      if (foldSheetName(sheet.name) === folded) return id;
    }
    return undefined;
  }

  getCell(sheetId: string | undefined, row: number, col: number): Cell | undefined {
    const sheet = this.getSheet(sheetId);
    return sheet.getCell(row, col);
  }

  /**
   * Build the FormulaGraph key for a (row, col) on the given sheet,
   * lazily materializing stable IDs if needed.
   */
  private graphKey(sheetId: string | undefined, row: number, col: number): string {
    const sheet = this.getSheet(sheetId);
    return getStableCellKey(sheet.ensureRowId(row), sheet.ensureColId(col));
  }

  /**
   * Resolver passed to the stable-AST converters so cross-sheet refs can
   * look up the target sheet's order maps.
   */
  private buildSheetResolver(): SheetResolver {
    return {
      getSheet: (name?: string): Sheet | undefined => {
        if (!name) return undefined;
        const id = this.getSheetIdByName(name);
        return id ? this.sheets.get(id) : undefined;
      },
    };
  }

  setCell(
    sheetId: string | undefined,
    row: number,
    col: number,
    cell: Partial<Cell>
  ): void {
    // Handle style pooling before storing
    if (cell.styleId) {
      // Style already pooled
    } else if (cell.styleId === undefined && 'style' in cell) {
      // Need to pool the style
      const styleId = this.stylePool.getOrCreate(cell.style as CellStyle);
      cell.styleId = styleId;
      delete (cell as Partial<Cell> & { style?: CellStyle }).style;
    }

    // Handle format pooling before storing
    if (cell.formatId) {
      // Format already pooled
    } else if (cell.formatId === undefined && 'format' in cell) {
      // Clean the format before pooling to ensure consistent keys
      const cleanedFormat = this.cleanFormat(cell.format as CellFormat);
      const formatId = this.formatPool.getOrCreate(cleanedFormat);
      cell.formatId = formatId;
      delete (cell as Partial<Cell> & { format?: CellFormat }).format;
    }

    const sheet = this.getSheet(sheetId);
    sheet.setCell(row, col, cell);

    this.mirrorCellWrite(sheet.id, row, col);

    this.events.emit('cellChange', {
      sheetId: sheet.id,
      row,
      col,
      cellKey: getCellKey(row, col),
    });
  }

  /** What an edit of a cell adds to its patch so the file's `cachedOnly` / `arraySpan` marks do not outlive the formula they described. */
  private importedFormulaFlagsCleared(sheetId: string | undefined, row: number, col: number): Partial<Cell> {
    const cell = this.getCell(sheetId, row, col);
    return cell?.cachedOnly || cell?.arraySpan ? { cachedOnly: undefined, arraySpan: undefined } : {};
  }

  setCellValue(sheetId: string | undefined, row: number, col: number, value: unknown): void {
    // Record history before making changes (unless we're undoing/redoing or in a batch)
    if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
      const currentCell = this.getCell(sheetId, row, col);
      const currentValue = currentCell?.value;
      if (currentValue !== value) {
        this.pushHistory(true);
      }
    }
    
    const cellKey = this.graphKey(sheetId, row, col);
    const hadFormula = this.formulaGraph.nodes.has(cellKey);

    // Remove formula if setting a direct value
    if (hadFormula) {
      this.formulaGraph.removeFormula(cellKey);
    }
    // Release any spill this cell anchored — its overlay must go.
    this.releaseSpill(sheetId, row, col);

    // Clear formula/formulaAst so a plain value never coexists with a stale
    // formula on the same cell.
    this.setCell(sheetId, row, col, {
      value: value as string | number | boolean | null,
      formula: undefined,
      formulaAst: undefined,
      ...this.importedFormulaFlagsCleared(sheetId, row, col),
    });

    // Recalculate dependents of this cell
    if (hadFormula || this.getCell(sheetId, row, col)?.value !== undefined) {
      this.recalculateDependents(cellKey, sheetId);
    }
  }

  getCellValue(sheetId: string | undefined, row: number, col: number): unknown {
    const cell = this.getCell(sheetId, row, col);
    return cell?.value ?? null;
  }

  /** The value shown at a cell filled by a dynamic-array spill, if any. */
  getSpilledValue(sheetId: string | undefined, row: number, col: number): unknown | undefined {
    return this.getSpillIndex(sheetId).spilledValueAt(row, col);
  }

  /** The bottom-right cell reached by any spill on a sheet, or undefined when nothing spills. */
  getSpillExtent(sheetId: string | undefined): { row: number; col: number } | undefined {
    let extent: { row: number; col: number } | undefined;
    for (const r of this.getSpillIndex(sheetId).regions()) {
      const row = r.anchorRow + r.rows - 1;
      const col = r.anchorCol + r.cols - 1;
      extent = { row: Math.max(extent?.row ?? 0, row), col: Math.max(extent?.col ?? 0, col) };
    }
    return extent;
  }

  /** Whether a cell is filled by a spill it does not itself anchor (read-only). */
  isSpilledCell(sheetId: string | undefined, row: number, col: number): boolean {
    return this.getSpillIndex(sheetId).isCovered(row, col);
  }

  /** The anchor position of the spill covering a cell, if any. */
  getSpillAnchor(
    sheetId: string | undefined,
    row: number,
    col: number
  ): { row: number; col: number } | undefined {
    return this.getSpillIndex(sheetId).anchorOf(row, col);
  }

  setFormula(sheetId: string | undefined, row: number, col: number, formula: string): void {
    // Record history before making changes (unless we're undoing/redoing or in a batch)
    if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
      const currentCell = this.getCell(sheetId, row, col);
      const currentFormula = currentCell?.formula;
      if (currentFormula !== formula) {
        this.pushHistory(true);
      }
    }
    
    const cellKey = this.graphKey(sheetId, row, col);
    const sheet = this.getSheet(sheetId);

    // Parse to numeric AST, then convert to stable AST (the source of truth).
    const parseResult = this.formulaParser.parse(formula, row, col);

    if (parseResult.error) {
      // A formula that does not parse shows its error. The cell must stop being a
      // formula of the previous text: drop the old graph node, spill and AST so a
      // later recalculation cannot bring the previous formula back.
      this.formulaGraph.removeFormula(cellKey);
      this.releaseSpill(sheetId, row, col);
      this.setCell(sheetId, row, col, {
        formula,
        formulaAst: undefined,
        ...this.importedFormulaFlagsCleared(sheetId, row, col),
        value: parseResult.error as CellValue,
      });
      this.recalculateDependents(cellKey, sheetId);
      return;
    }

    const resolver = this.buildSheetResolver();
    const formulaAst = toStableAst(parseResult.ast, resolver, sheet, row, col);
    const { deps: stableDeps, volatile } = this.formulaDependencies(formulaAst, sheet.id);

    this.formulaGraph.addFormula(cellKey, formula, stableDeps, volatile);

    // Store both AST (truth) and input string (display cache; gets refreshed
    // from the AST on every evaluation).
    this.setCell(sheetId, row, col, { formula, formulaAst, ...this.importedFormulaFlagsCleared(sheetId, row, col) });

    // Evaluate and store result
    this.evaluateFormula(sheetId, row, col);

    // Recalculate dependents
    this.recalculateDependents(cellKey, sheetId);
  }

  getSelection(): Selection {
    return { ...this.selection };
  }

  setSelection(selection: Selection): void {
    this.selection = selection;
    this.events.emit('cellSelection', { selection });
  }

  batch(operations: () => void): void {
    // Record history before batch operations (unless we're undoing/redoing)
    if (!this.isUndoing && !this.isRedoing) {
      this.isBatching = true;
      this.recordHistory();
    }
    this.events.batch(operations);
    this.isBatching = false;
  }

  on(event: EventType, handler: EventHandler): () => void {
    return this.events.on(event, handler);
  }

  off(event: EventType, handler: EventHandler): void {
    this.events.off(event, handler);
  }

  getFormulaGraph(): FormulaGraphImpl {
    return this.formulaGraph;
  }

  getStylePool(): StylePool {
    return this.stylePool;
  }

  getFormatPool(): FormatPool {
    return this.formatPool;
  }

  /**
   * Get the calculated value of a cell (evaluates formulas)
   */
  getCellCalculatedValue(sheetId: string | undefined, row: number, col: number): unknown {
    const cell = this.getCell(sheetId, row, col);
    const cellKey = this.graphKey(sheetId, row, col);
    
    // If cell has a formula, evaluate it
    if (cell?.formula) {
      const formulaNode = this.formulaGraph.nodes.get(cellKey);
      
      // Return cached value if available and not dirty
      if (formulaNode && !formulaNode.isDirty && formulaNode.cachedValue !== undefined) {
        return formulaNode.cachedValue;
      }
      
      // Check for circular reference BEFORE evaluating
      if (this.evaluatingCells.has(cellKey)) {
        // This cell is already being evaluated - circular reference!
        this.circularSeen.push(cellKey);
        return '#CIRCULAR!';
      }
      
      // Evaluate formula
      return this.evaluateFormula(sheetId, row, col);
    }

    // A cell with no formula of its own may still be covered by a spill.
    const spilled = this.getSpillIndex(sheetId).spilledValueAt(row, col);
    if (spilled !== undefined) return spilled;

    // Return direct value
    // For empty cells, return 0 (standard spreadsheet behavior for numeric formulas)
    // For cells with values, return the actual value (string, number, boolean, etc.)
    if (!cell) return 0;
    
    // Return the actual value - don't convert null/undefined to 0 here
    // The formula parser will handle type conversion as needed
    if (cell.value === null || cell.value === undefined) {
      return 0; // Empty cells return 0 for numeric calculations
    }
    
    return cell.value;
  }

  /**
   * Evaluate a formula and store the result
   */
  private evaluateFormula(sheetId: string | undefined, row: number, col: number): unknown {
    const result = this.evaluateFormulaCell(sheetId, row, col);
    this.syncArraySpan(sheetId, row, col);
    return result;
  }

  /**
   * A dynamic-array formula read from a file carries the extent the file gave it (`arraySpan`); once the engine has evaluated it
   * the extent is what the engine produced (the live spill region, or one cell), so the model and a later save agree with what is shown.
   */
  private syncArraySpan(sheetId: string | undefined, row: number, col: number): void {
    const span = this.getCell(sheetId, row, col)?.arraySpan;
    // a legacy array formula keeps its extent
    if (!span?.spill) return;
    const region = this.getSpillIndex(sheetId).regionAt(row, col);
    const rows = region?.rows ?? 1;
    const cols = region?.cols ?? 1;
    if (rows !== span.rows || cols !== span.cols) this.setCell(sheetId, row, col, { arraySpan: { rows, cols, spill: true } });
  }

  /**
   * Gives a legacy array formula back what its file saved: the formula is a cached-only one (the file's text, the saved value at its
   * cell, never recalculated) and the cells of its range hold the saved ones. For an import whose engine result is not the saved one.
   * With `recalculate` the formulas reading the range are evaluated again (an import that recalculates: they were computed from the
   * engine's result, which is no longer what the range holds).
   */
  keepSavedArray(sheetId: string | undefined, row: number, col: number, formula: string, anchor: Cell['value'], saved: Array<Array<Cell | undefined>>, recalculate: boolean): void {
    this.formulaGraph.removeFormula(this.graphKey(sheetId, row, col));
    this.releaseSpill(sheetId, row, col);
    saved.forEach((line, r) => line.forEach((cell, c) => cell && this.setCell(sheetId, row + r, col + c, { ...cell })));
    this.setCell(sheetId, row, col, { formula, formulaAst: undefined, value: anchor, cachedOnly: true });
    if (!recalculate) return;
    const members: string[] = [];
    saved.forEach((line, r) => line.forEach((cell, c) => cell && members.push(this.graphKey(sheetId, row + r, col + c))));
    this.recalculateDependents(this.graphKey(sheetId, row, col), sheetId, members);
  }

  /**
   * For an import: a one-cell formula (not value-volatile: no RAND, NOW, INDIRECT in it or in a name it uses; OFFSET is deterministic) is evaluated now (an import that keeps the saved results has not) and held to the result the file saved:
   * when `matches` says the engine's is not that one, it becomes a cached-only formula (the file's text, the
   * saved value, never recalculated) and true is returned. Otherwise the saved value stays (an import that recalculates keeps the engine's). With `recalculate` the
   * formulas reading a cell that was kept are evaluated again. False when the cell is no calculated formula.
   */
  keepSavedFormula(sheetId: string | undefined, row: number, col: number, formula: string, saved: Cell['value'], matches: (engine: unknown) => boolean, recalculate: boolean): boolean {
    const key = this.graphKey(sheetId, row, col);
    const node = this.formulaGraph.nodes.get(key);
    if (!node) return false;
    if (node.volatile && this.isValueVolatile(sheetId, row, col)) return false;
    const engine = this.evaluateFormulaCell(sheetId, row, col);
    if (matches(engine)) {
      if (!recalculate) {
        this.setCell(sheetId, row, col, { value: saved });
        this.formulaGraph.markClean(key, saved);
      }
      return false;
    }
    this.formulaGraph.removeFormula(key);
    this.setCell(sheetId, row, col, { formula, formulaAst: undefined, value: saved, cachedOnly: true });
    if (recalculate) this.recalculateDependents(key, sheetId);
    return true;
  }

  /** Whether the formula of a cell (or a name it uses) calls a function whose result differs by nature from one calculation to the next (RAND, NOW, INDIRECT). */
  private isValueVolatile(sheetId: string | undefined, row: number, col: number): boolean {
    const ast = this.getCell(sheetId, row, col)?.formulaAst as StableFormulaNode; // (a graph node has one)
    let volatile = formulaIsValueVolatile(ast);
    if (!volatile) this.forEachUsedName(ast, this.getSheet(sheetId).id, (inner) => void (volatile = volatile || formulaIsValueVolatile(inner)));
    return volatile;
  }

  /** The spill region a cell anchors (extent and values), or undefined when it does not spill. */
  getSpillRegion(sheetId: string | undefined, row: number, col: number): { rows: number; cols: number; values: unknown[][] } | undefined {
    const region = this.getSpillIndex(sheetId).regionAt(row, col);
    return region && { rows: region.rows, cols: region.cols, values: region.values };
  }

  /**
   * What the engine evaluates a formula with, for the cell at `cursor` of the sheet (the cursor is read when a range is resolved: a runner that keeps one context for many cells moves it). `readOnly` is the
   * context of a conditional format rule (S17): a formula cell is read as the value stored in it, never calculated (so nothing is written, marked in the graph or emitted), and the anchor of a spill is not evaluated.
   */
  private makeEvaluationContext(sheetId: string | undefined, cursor: { row: number; col: number }, readOnly: boolean) {
    const sheet = this.getSheet(sheetId);
    const resolver = this.buildSheetResolver();
    // INDIRECT("Total") reads the name as a formula would; a name that uses INDIRECT of itself is cut off after MAX_NAME_EXPANSIONS reads
    let nameReads = 0;
    const nameForIndirect = (text: string): ParsedFormulaNode | undefined => {
      const names = this.nameContext(resolver);
      const found = lookupName({ value: text }, sheet.id, names);
      if (found === undefined || found === 'ref' || found.ast === undefined) return undefined;
      if (++nameReads > MAX_NAME_EXPANSIONS) throw new Error('#REF!');
      try {
        return expandNames(names.numeric(found), sheet.id, names);
      } catch {
        throw new Error('#REF!'); // (a reference of the name is gone)
      }
    };
    return {
      getCellValue: (r: number, c: number, sId?: string, sheetName?: string) => {
        let targetSheetId = sId ?? sheetId;
        if (sheetName) {
          const resolvedSheetId = this.getSheetIdByName(sheetName);
          if (resolvedSheetId) {
            targetSheetId = resolvedSheetId;
          } else {
            return '#REF!';
          }
        }
        // A blank cell is null (EMPTY), not 0: ISBLANK, &, ISNUMBER, comparisons
        // and COUNT-style functions must tell it apart from a real 0 or "".
        return this.getRangeCellValue(targetSheetId, r, c, readOnly);
      },
      getRangeValues: (range: RangeReference, sId?: string, sheetName?: string) => {
        let targetSheetId = sId ?? sheetId;
        if (sheetName) {
          const resolvedSheetId = this.getSheetIdByName(sheetName);
          if (resolvedSheetId) {
            targetSheetId = resolvedSheetId;
          } else {
            return [];
          }
        }
        return this.getRangeValues(targetSheetId, range, cursor.row, cursor.col, readOnly);
      },
      getSheetIdByName: (sheetName: string) => {
        return this.getSheetIdByName(sheetName);
      },
      isCellFormula: (r: number, c: number, sheetName?: string) => {
        let targetSheetId: string | undefined = sheetId;
        if (sheetName) {
          const resolvedSheetId = this.getSheetIdByName(sheetName);
          if (!resolvedSheetId) return false;
          targetSheetId = resolvedSheetId;
        }
        const target = this.getCell(targetSheetId, r, c);
        return !!(target && (target.formula || target.formulaAst));
      },
      getSheetNames: () => this.getSheetNames(),
      ...(this.names.size > 0 ? { resolveName: nameForIndirect } : {}),
      dateSystem: this.date1904 ? (1904 as const) : (1900 as const),
      getSpillRegion: (r: number, c: number, sheetName?: string) => {
        // (A sheet that no longer exists never gets this far: its reference is #REF! already.)
        const targetSheetId = sheetName ? this.getSheetIdByName(sheetName) : sheetId;
        // The anchor may not have been evaluated yet in this pass (a full
        // recalculation runs in sheet order): evaluating it registers its spill.
        if (!readOnly) this.getCellCalculatedValue(targetSheetId, r, c);
        const region = this.getSpillIndex(targetSheetId).regionAt(r, c);
        return region && { rows: region.rows, cols: region.cols, values: region.values };
      },
    };
  }

  private evaluateFormulaCell(sheetId: string | undefined, row: number, col: number): unknown {
    const cellKey = this.graphKey(sheetId, row, col);
    const cell = this.getCell(sheetId, row, col);

    // A formula the engine cannot evaluate keeps the result the file saved for it (cached-only), whatever changes under it
    if (!cell?.formula || cell.cachedOnly) {
      return cell?.value ?? null;
    }

    // Check for circular reference BEFORE adding to evaluatingCells
    if (this.evaluatingCells.has(cellKey)) {
      this.circularSeen.push(cellKey);
      const error = '#CIRCULAR!';
      this.formulaGraph.markClean(cellKey, error);
      this.setCell(sheetId, row, col, { value: error });
      return error;
    }

    // Add to evaluating cells to detect circular references
    this.evaluatingCells.add(cellKey);

    // the display text of the formula as its stable AST renders it: an error result keeps it up to date too (`=1/0+A1` follows an insert)
    let refreshedText = cell.formula;
    try {
      const sheet = this.getSheet(sheetId);
      const resolver = this.buildSheetResolver();

      // Source of truth is cell.formulaAst (stable). If only the legacy
      // string is present, parse it and upgrade in place.
      let stableAst: StableFormulaNode | undefined = cell.formulaAst;
      if (!stableAst) {
        const parsed = this.formulaParser.parse(cell.formula, row, col);
        if (parsed.error) {
          // An imported formula the engine cannot parse keeps the value the file saved
          // for it (and its text); a formula typed in already holds its error as its value.
          this.evaluatingCells.delete(cellKey);
          const kept = cell.value as CellValue;
          this.formulaGraph.markClean(cellKey, kept);
          return kept;
        }
        stableAst = toStableAst(parsed.ast, resolver, sheet, row, col);
        // Persist the upgraded AST so future evaluations skip the re-parse.
        this.setCell(sheetId, row, col, { formulaAst: stableAst });
      }

      // Convert stable refs back to numeric for the evaluator. Any ref whose
      // target row/col ID has been deleted bubbles up as a #REF! error.
      let numericAst;
      try {
        numericAst = fromStableAst(stableAst, resolver, sheet, row, col);
      } catch (e) {
        if (e instanceof StableRefDeletedError) {
          this.evaluatingCells.delete(cellKey);
          this.formulaGraph.markClean(cellKey, '#REF!' as CellValue);
          this.setCell(sheetId, row, col, {
            value: '#REF!' as CellValue,
            formula: renderStableAst(stableAst, resolver, sheet),
          });
          return '#REF!';
        }
        throw e;
      }

      // A defined name in the formula is replaced by what it refers to (the display string below keeps the name)
      if (this.names.size > 0) numericAst = expandNames(numericAst, sheet.id, this.nameContext(resolver));

      // Refresh the display string from the AST so the user sees A1
      // notation that tracks structural edits (insert/delete/sort).
      const refreshedFormula = renderStableAst(stableAst, resolver, sheet);
      refreshedText = refreshedFormula;

      const evaluationContext = this.makeEvaluationContext(sheetId, { row, col }, false);

      let result = this.formulaParser.evaluate(numericAst, evaluationContext, row, col);
      // A formula that resolves to a blank cell shows 0, as in Excel (=B1 with B1 empty).
      if (result === null || result === undefined) result = 0;
      this.evaluatingCells.delete(cellKey);

      // A legacy (CSE) array formula keeps the extent it was entered over: its result is cut to it, or padded with #N/A (a scalar
      // fills it), so a one-cell one is its first value
      if (cell.arraySpan && !cell.arraySpan.spill) result = fitToExtent(result, cell.arraySpan);
      // a reference that spills (`=A1:A3`) shows its blank cells as 0, as the plan's Excel values have it; the result of any other formula keeps its blanks
      else if (Array.isArray(result) && isPlainReference(numericAst)) result = blanksAsZero(result as unknown[][]);
      // An array result spills into a block of cells.
      if (Array.isArray(result)) {
        return this.applySpill(sheetId, row, col, cellKey, result as unknown[][], refreshedFormula);
      }
      // No longer an array result — release any spill region this cell anchored.
      this.releaseSpill(sheetId, row, col);

      // Handle division by zero / other non-finite results.
      if (typeof result === 'number' && !isFinite(result)) {
        const error = result === Infinity || result === -Infinity ? '#DIV/0!' : '#NUM!';
        this.formulaGraph.markClean(cellKey, error);
        this.setCell(sheetId, row, col, { value: error, formula: refreshedFormula });
        return error;
      }

      // Store the scalar result with the refreshed display string.
      return this.storeFormulaResult(
        sheetId,
        row,
        col,
        cellKey,
        result as CellValue,
        refreshedFormula
      );
    } catch (error) {
      this.evaluatingCells.delete(cellKey);
      this.releaseSpill(sheetId, row, col);
      const raw = error instanceof Error ? error.message : '';
      // Only surface a spreadsheet error token (starts with '#'). A raw JS
      // exception message (e.g. "Invalid string length" from REPT) would
      // otherwise be stored as the cell value; normalize it to #VALUE!.
      const errorMsg = raw.startsWith('#') ? raw : '#VALUE!';
      this.formulaGraph.markClean(cellKey, errorMsg as CellValue);
      this.setCell(sheetId, row, col, { value: errorMsg as CellValue, formula: refreshedText });
      return errorMsg;
    }
  }

  /**
   * Values of a whole-column (`A:C`) or whole-row (`1:3`) range. The unbounded
   * axis is bounded to the sheet's used range (the last row, or column, holding a
   * value, a formula or a spilled value anywhere on the sheet), so two whole
   * columns on one sheet always have the same height and `A:A*B:B` lines up. The
   * bounded axis keeps its nominal size, except that a span of more than
   * WHOLE_AXIS_TRIM_SPAN rows or columns (`A:XFD`, `1:1048576`) is trimmed to the
   * used range as well, so such a range costs what the data costs, not the
   * sheet's size. One pass over the stored cells fills the grid.
   */
  private getWholeRangeValues(
    sheetId: string | undefined,
    whole: 'column' | 'row',
    minRow: number,
    maxRow: number,
    minCol: number,
    maxCol: number,
    readOnly: boolean
  ): unknown[][] {
    const hits: Array<[number, number, Cell]> = [];
    let usedRow = 0; // sheet-wide used extent
    let usedCol = 0;
    for (const [r, c, cell] of this.getSheet(sheetId).entries()) {
      if (cell.value == null && !cell.formula) continue;
      if (r > usedRow) usedRow = r;
      if (c > usedCol) usedCol = c;
      if (r >= minRow && r <= maxRow && c >= minCol && c <= maxCol) hits.push([r, c, cell]);
    }
    const spills: SpillRegion[] = [];
    for (const region of this.getSpillIndex(sheetId).regions()) {
      usedRow = Math.max(usedRow, region.anchorRow + region.rows - 1);
      usedCol = Math.max(usedCol, region.anchorCol + region.cols - 1);
      spills.push(region);
    }
    const trim = (min: number, max: number, used: number): number =>
      max - min + 1 > WHOLE_AXIS_TRIM_SPAN ? Math.max(min, Math.min(max, used)) : max;
    const lastRow = whole === 'column' ? Math.max(minRow, Math.min(maxRow, usedRow)) : trim(minRow, maxRow, usedRow);
    const lastCol = whole === 'row' ? Math.max(minCol, Math.min(maxCol, usedCol)) : trim(minCol, maxCol, usedCol);
    const grid: unknown[][] = [];
    for (let r = minRow; r <= lastRow; r++) grid.push(new Array<unknown>(lastCol - minCol + 1).fill(null));
    for (const [r, c, cell] of hits) {
      grid[r - minRow][c - minCol] = cell.formula && !readOnly ? this.getCellCalculatedValue(sheetId, r, c) : cell.value;
    }
    // (the entry a data validation judges stands in its cell while its formula runs)
    const over = this.dvOverride;
    if (over !== undefined && over.row >= minRow && over.row <= lastRow && over.col >= minCol && over.col <= lastCol && over.sheetId === this.getSheet(sheetId).id) grid[over.row - minRow][over.col - minCol] = over.value;
    for (const region of spills) {
      for (let dr = 0; dr < region.rows; dr++) {
        for (let dc = 0; dc < region.cols; dc++) {
          const r = region.anchorRow + dr;
          const c = region.anchorCol + dc;
          if ((dr === 0 && dc === 0) || r < minRow || r > lastRow || c < minCol || c > lastCol) continue;
          grid[r - minRow][c - minCol] = region.values[dr][dc];
        }
      }
    }
    return grid;
  }

  /**
   * Get values from a range for formula evaluation
   * Note: Range references are already resolved to absolute positions during parsing,
   * but we keep the currentRow/currentCol parameters for consistency with the API
   */
  private getRangeValues(
    sheetId: string | undefined,
    range: RangeReference,
    currentRow: number,
    currentCol: number,
    readOnly: boolean
  ): unknown[][] {
    const { start, end } = range;
    
    // Resolve relative references to absolute positions
    const startRow = start.rowAbsolute ? start.row : currentRow + start.row;
    const endRow = end.rowAbsolute ? end.row : currentRow + end.row;
    const startCol = start.colAbsolute ? start.col : currentCol + start.col;
    const endCol = end.colAbsolute ? end.col : currentCol + end.col;
    
    const minRow = Math.min(startRow, endRow);
    const maxRow = Math.max(startRow, endRow);
    const minCol = Math.min(startCol, endCol);
    const maxCol = Math.max(startCol, endCol);
    const MAX_RANGE_EVAL_CELLS = 100_000;

    // A whole-column / whole-row range (`A:A`, `1:1`) is bounded to the used range.
    if (range.whole) return this.getWholeRangeValues(sheetId, range.whole, minRow, maxRow, minCol, maxCol, readOnly);

    let effMaxRow = maxRow;
    let effMaxCol = maxCol;
    if ((maxRow - minRow + 1) * (maxCol - minCol + 1) > MAX_RANGE_EVAL_CELLS) {
      // Guard against an enormous range (e.g. =SUM(A1:A1048576)) freezing the main
      // thread. Cells past the sheet's populated extent are empty and contribute
      // nothing, so clamp the iteration to the actual data. Only pay the O(cells)
      // extent scan for an oversized range — normal ranges iterate directly.
      const sheet = this.getSheet(sheetId);
      let dataMaxRow = 0;
      let dataMaxCol = 0;
      for (const [r, c] of sheet.entries()) {
        if (r > dataMaxRow) dataMaxRow = r;
        if (c > dataMaxCol) dataMaxCol = c;
      }
      effMaxRow = Math.min(maxRow, dataMaxRow);
      effMaxCol = Math.min(maxCol, dataMaxCol);
    }

    const values: unknown[][] = [];
    for (let row = minRow; row <= effMaxRow; row++) {
      const rowValues: unknown[] = [];
      for (let col = minCol; col <= effMaxCol; col++) {
        rowValues.push(this.getRangeCellValue(sheetId, row, col, readOnly));
      }
      values.push(rowValues);
    }

    return values;
  }

  /**
   * Value of a cell as seen inside a range. Unlike getCellCalculatedValue this
   * yields `null` (not `0`) for a truly-empty cell, so blank-aware aggregates
   * (AVERAGE/COUNT/COUNTA/MIN/MEDIAN/COUNTBLANK/STDEV…) can distinguish an empty
   * cell from a real 0. Numeric coercion still treats null as 0 (toNum(null)===0),
   * so SUM and arithmetic are unaffected. Single-cell refs (=A1+B1) keep going
   * also read blank as null (EMPTY) via the evaluation context; only the public
   * getCellCalculatedValue still reports 0 for a blank cell.
   */
  private getRangeCellValue(sheetId: string | undefined, row: number, col: number, readOnly: boolean): unknown {
    // (the entry a data validation judges stands in its cell while its formula runs)
    const over = this.dvOverride;
    if (over !== undefined && over.row === row && over.col === col && over.sheetId === this.getSheet(sheetId).id) return over.value;
    const cell = this.getCell(sheetId, row, col);
    // (a read-only context, S17: a formula cell is the value stored in it)
    if (cell?.formula) return readOnly ? (cell.value ?? null) : this.getCellCalculatedValue(sheetId, row, col);
    const spilled = this.getSpillIndex(sheetId).spilledValueAt(row, col);
    if (spilled !== undefined) return spilled;
    if (!cell || cell.value === null || cell.value === undefined) return null;
    return cell.value;
  }

  /**
   * Recalculate every cell that transitively depends on the given cell.
   * Each dependent is evaluated exactly once per pass, in topological order, so
   * a cell reachable by several paths is not recomputed several times. Cells in
   * (or downstream of) a dependency cycle are reported as #CIRCULAR!.
   *
   * When a recomputed formula spills (or stops spilling), the cells in its
   * footprint are fed back as seeds for another pass, so formulas that read a
   * spilled cell pick up the change. The loop runs to a fixed point.
   */
  private recalculateDependents(cellKey: string, _sheetId: string | undefined, extraSeeds: string[] = []): void {
    // Cell keys are globally unique, so dependents (and range corners) are
    // resolved against the whole workbook — a formula on another sheet that
    // references this cell is found and re-evaluated on its own sheet.
    //
    // resolveGlobalCell is O(sheets); it's called per dirty key and per range
    // corner in the containment scan, so memoize it for the duration of this
    // recalc. Cell positions don't shift mid-recalc, so the cache stays valid.
    const locCache = new Map<string, { sheetId: string; row: number; col: number } | undefined>();
    const resolveCell = (key: string) => {
      let loc = locCache.get(key);
      if (loc === undefined && !locCache.has(key)) {
        loc = this.resolveGlobalCell(key);
        locCache.set(key, loc);
      }
      return loc;
    };

    this.circularSeen = []; // cycles met so far are settled by this pass
    let seeds = [cellKey, ...extraSeeds, ...this.spillSeeds];
    this.spillSeeds = [];

    for (let pass = 0; pass < 64 && seeds.length > 0; pass++) {
      const { dirty, edges } = this.formulaGraph.collectDirty(seeds, resolveCell);
      if (dirty.size === 0) break;

      const { ordered, cyclic } = this.formulaGraph.topologicalOrder(dirty, edges);
      for (const key of ordered) {
        const loc = resolveCell(key);
        if (loc) {
          this.evaluateFormula(loc.sheetId, loc.row, loc.col);
        }
      }
      if (cyclic.length > 0) this.resolveCycles(cyclic, edges, resolveCell);

      // Spill footprints touched this pass become the seeds for the next.
      seeds = this.spillSeeds;
      this.spillSeeds = [];
    }
  }

  /**
   * Settle formulas that sit on (or downstream of) a dependency cycle. Cells on
   * the cycle take the configured circular-reference value (0 like Excel, or
   * #REF!); in those modes cells merely downstream of it are computed normally
   * from that value. A 'circularReference' event reports the cells on the cycle.
   */
  private resolveCycles(
    cyclic: string[],
    edges: Map<string, Set<string>>,
    resolveCell: (key: string) => { sheetId: string; row: number; col: number } | undefined
  ): void {
    const legacy = this.circularReferenceMode === 'error';
    const members = legacy ? new Set(cyclic) : this.formulaGraph.cycleMembers(cyclic, edges);
    const value = this.circularValue();
    const reported: Array<{ sheetId: string; row: number; col: number }> = [];
    for (const key of members) {
      const loc = resolveCell(key);
      if (!loc) continue;
      this.formulaGraph.markClean(key, value);
      this.setCell(loc.sheetId, loc.row, loc.col, { value });
      reported.push(loc);
    }
    if (!legacy) {
      const downstream = new Set(cyclic.filter((k) => !members.has(k)));
      if (downstream.size > 0) {
        const { ordered } = this.formulaGraph.topologicalOrder(downstream, edges);
        for (const key of ordered) {
          const loc = resolveCell(key);
          if (loc) this.evaluateFormula(loc.sheetId, loc.row, loc.col);
        }
      }
    }
    if (reported.length > 0) this.events.emit('circularReference', { cells: reported });
  }

  /** What a cell on a dependency cycle evaluates to. */
  private circularValue(): CellValue {
    switch (this.circularReferenceMode) {
      case 'ref':
        return '#REF!' as CellValue;
      case 'error':
        return '#CIRCULAR!' as CellValue;
      default:
        return 0;
    }
  }

  /** How circular references evaluate: 0 (Excel, default), `#REF!`, or the diagnostic `#CIRCULAR!` token. */
  getCircularReferenceMode(): CircularReferenceMode {
    return this.circularReferenceMode;
  }

  setCircularReferenceMode(mode: CircularReferenceMode): void {
    if (mode === this.circularReferenceMode) return;
    this.circularReferenceMode = mode;
    this.recalculateAllFormulas();
  }

  /**
   * Resolve a global cell key to its owning sheet and position. Keys are
   * globally unique, so at most one sheet matches. O(number of sheets), which
   * is fine for the handful of sheets a real workbook has.
   */
  private resolveGlobalCell(
    key: string,
  ): { sheetId: string; row: number; col: number } | undefined {
    // A whole-column / whole-row dependency key has the unbounded axis' id
    // WHOLE_AXIS_ID: it resolves on the bounded axis only (0 on the other).
    if (key.startsWith(`${WHOLE_AXIS_ID}:`) || key.endsWith(`:${WHOLE_AXIS_ID}`)) {
      const { rowId, colId } = parseStableCellKey(key);
      for (const [id, sheet] of this.sheets) {
        const row = rowId === WHOLE_AXIS_ID ? 0 : sheet.getRowIndex(rowId);
        const col = colId === WHOLE_AXIS_ID ? 0 : sheet.getColIndex(colId);
        if (row !== undefined && col !== undefined) return { sheetId: id, row, col };
      }
      return undefined;
    }
    for (const [id, sheet] of this.sheets) {
      const idx = sheet.stableKeyToIndices(key);
      if (idx) return { sheetId: id, row: idx.row, col: idx.col };
    }
    return undefined;
  }

  /**
   * Re-evaluate every formula in the workbook. Used after a structural sheet
   * change (delete/rename) that can invalidate cross-sheet references anywhere.
   */
  private recalculateAllFormulas(): void {
    // Clear the spill overlay first — it's keyed by absolute row/col, so a
    // structural edit (insert/delete row/col, sort) that shifts or removes a
    // spill anchor would otherwise leave orphaned coverage (ghost `isSpilled`
    // cells) and make a re-spill collide with its own stale footprint (`#SPILL!`).
    // Re-evaluating every formula below rebuilds it fresh, as setData does.
    this.spillIndexes.clear();
    // Invalidate every cached formula value first. evaluateFormula pulls its
    // dependencies through getCellCalculatedValue, which returns a node's cached
    // value while it is clean — so without this, a formula evaluated before a
    // dependency it forward-references (in arbitrary sheet.entries() order) would
    // read the pre-change cached value (e.g. a stale number instead of #REF!).
    this.formulaGraph.markAllDirty();
    this.circularSeen = [];
    for (const [sheetId, sheet] of this.sheets.entries()) {
      for (const [row, col, cell] of sheet.entries()) {
        if (cell.formula) this.evaluateFormula(sheetId, row, col);
      }
    }
    this.settleCircularMarkers();
  }

  /**
   * A cycle met while evaluating in sheet order is only a marker: settle it
   * through the dependency graph, which knows which cells are on the cycle.
   */
  private settleCircularMarkers(): void {
    if (this.circularSeen.length === 0) return;
    const seen = [...new Set(this.circularSeen)];
    this.circularSeen = [];
    this.recalculateDependents(seen[0], undefined, seen.slice(1));
  }

  /**
   * Rewrite every formula's references to renamed sheets (folded old name to new name, in one pass) so they follow the
   * new name (Excel behavior) instead of breaking to #REF!. The display string
   * is refreshed from the AST on the next evaluation.
   */
  private rewriteSheetNamesInFormulas(renames: ReadonlyMap<string, string>): NameEntry[] {
    if (renames.size === 0) return [];
    for (const [, sheet] of this.sheets.entries()) {
      for (const [, , cell] of sheet.entries()) {
        if (cell.formulaAst) renameSheetsInAst(cell.formulaAst, renames);
      }
    }
    // the formulas of the conditional format rules follow (a copy is edited: the history keeps the tree it has)
    this.rewriteCfTrees((tree) => {
      const copy = cloneStableAst(tree);
      renameSheetsInAst(copy, renames);
      return JSON.stringify(copy) === JSON.stringify(tree) ? undefined : copy;
    });
    // the defined names follow too (a copy is edited: the history keeps the AST it has)
    for (const entry of Array.from(this.names.values())) {
      if (!entry.ast) continue;
      const ast = cloneStableAst(entry.ast);
      renameSheetsInAst(ast, renames);
      this.names.set({ ...entry, ast });
    }
    return this.refreshNameTexts();
  }

  /** The spill overlay for a sheet, created lazily. */
  private getSpillIndex(sheetId: string | undefined): SpillIndex {
    const id = this.getSheet(sheetId).id;
    let index = this.spillIndexes.get(id);
    if (!index) {
      index = new SpillIndex();
      this.spillIndexes.set(id, index);
    }
    return index;
  }

  /** Queue every cell of a spill region for the next recalculation pass. */
  private pushSpillSeeds(sheetId: string | undefined, region: SpillRegion): void {
    for (let r = 0; r < region.rows; r++) {
      for (let c = 0; c < region.cols; c++) {
        this.spillSeeds.push(this.graphKey(sheetId, region.anchorRow + r, region.anchorCol + c));
      }
    }
  }

  /** The footprint of an array result at (row, col), minus the anchor, as ≤2 stable-key rectangles. */
  private spillFootprintRects(
    sheetId: string | undefined,
    row: number,
    col: number,
    rows: number,
    cols: number
  ): RangeDependency[] {
    const rect = (r0: number, c0: number, r1: number, c1: number): RangeDependency => ({
      startKey: this.graphKey(sheetId, r0, c0),
      endKey: this.graphKey(sheetId, r1, c1),
    });
    const rects: RangeDependency[] = [];
    if (cols > 1) rects.push(rect(row, col + 1, row, col + cols - 1)); // rest of the anchor's row
    if (rows > 1) rects.push(rect(row + 1, col, row + rows - 1, col + cols - 1)); // the rows below
    return rects;
  }

  /** Release any spill region anchored at a cell (it no longer returns an array). */
  private releaseSpill(sheetId: string | undefined, row: number, col: number): void {
    this.formulaGraph.setSpillFootprint(this.graphKey(sheetId, row, col), []);
    const previous = this.getSpillIndex(sheetId).unregister(row, col);
    if (previous) this.pushSpillSeeds(sheetId, previous);
  }

  /** Store a scalar formula result on its cell and mark the graph node clean. */
  private storeFormulaResult(
    sheetId: string | undefined,
    row: number,
    col: number,
    cellKey: string,
    value: CellValue,
    refreshedFormula: string
  ): unknown {
    this.formulaGraph.markClean(cellKey, value);
    const currentCell = this.getCell(sheetId, row, col);
    if (currentCell) {
      this.setCell(sheetId, row, col, { ...currentCell, value, formula: refreshedFormula });
    }
    return value;
  }

  /**
   * Spill a formula's 2D array result into a block of cells. The anchor cell
   * keeps the formula and shows the array's top-left value; the rest of the
   * array is a derived overlay. A blocked target cell yields #SPILL!.
   */
  private applySpill(
    sheetId: string | undefined,
    row: number,
    col: number,
    cellKey: string,
    array: unknown[][],
    refreshedFormula: string
  ): unknown {
    const spill = this.getSpillIndex(sheetId);
    const matrix = array.length > 0 && Array.isArray(array[0]) ? array : [array];
    const rows = matrix.length;
    const cols = matrix[0]?.length ?? 0;

    const previous = spill.unregister(row, col);
    if (previous) this.pushSpillSeeds(sheetId, previous);
    this.formulaGraph.setSpillFootprint(cellKey, []);

    // A 1x1 array is just a scalar.
    if (rows <= 1 && cols <= 1) {
      return this.storeFormulaResult(
        sheetId,
        row,
        col,
        cellKey,
        (matrix[0]?.[0] ?? null) as CellValue,
        refreshedFormula
      );
    }

    // A target cell holding real content, or already covered by another
    // spill, blocks this one.
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        if (r === 0 && c === 0) continue; // the anchor itself
        const tr = row + r;
        const tc = col + c;
        const target = this.getCell(sheetId, tr, tc);
        const occupied = !!(target && (target.value != null || target.formula || target.formulaAst));
        if (occupied || spill.isCovered(tr, tc)) {
          // Re-evaluate when anything in the would-be footprint changes, so the
          // spill appears once the blocker is cleared.
          this.formulaGraph.setSpillFootprint(cellKey, this.spillFootprintRects(sheetId, row, col, rows, cols));
          return this.storeFormulaResult(sheetId, row, col, cellKey, '#SPILL!', refreshedFormula);
        }
      }
    }

    const region: SpillRegion = { anchorRow: row, anchorCol: col, rows, cols, values: matrix };
    spill.register(region);
    this.pushSpillSeeds(sheetId, region);
    return this.storeFormulaResult(
      sheetId,
      row,
      col,
      cellKey,
      matrix[0][0] as CellValue,
      refreshedFormula
    );
  }

  /**
   * Create a snapshot of the current workbook state
   */
  private createSnapshot(): WorkbookSnapshot {
    const sheets = new Map<string, SheetSnapshot>();

    for (const [sheetId, sheet] of this.sheets.entries()) {
      // Deep clone cells (stable keys are immutable strings; cells get shallow-cloned)
      const cells = new Map<string, Cell>();
      for (const [key, cell] of sheet.cells.entries()) {
        cells.set(key, { ...cell });
      }

      // Snapshot order maps (cloned so later mutations don't leak in)
      const { rowOrder, colOrder } = sheet.snapshotOrderMaps();

      // Deep clone config
      const config = {
        ...sheet.config,
        rowHeights: sheet.config.rowHeights ? new Map(sheet.config.rowHeights) : undefined,
        colWidths: sheet.config.colWidths ? new Map(sheet.config.colWidths) : undefined,
        colStyles: sheet.config.colStyles ? new Map(sheet.config.colStyles) : undefined,
        rowStyles: sheet.config.rowStyles ? new Map(sheet.config.rowStyles) : undefined,
        hiddenRows: sheet.config.hiddenRows ? new Set(sheet.config.hiddenRows) : undefined,
        hiddenCols: sheet.config.hiddenCols ? new Set(sheet.config.hiddenCols) : undefined,
        mergedRegions: sheet.config.mergedRegions
          ? sheet.config.mergedRegions.map((r) => ({ ...r }))
          : undefined,
        autoFilter: sheet.config.autoFilter ? { ...sheet.config.autoFilter } : undefined,
        sortRegion: sheet.config.sortRegion ? { ...sheet.config.sortRegion } : undefined,
        sortExtra: sanitizeSortExtra(sheet.config.sortExtra),
      };

      sheets.set(sheetId, {
        id: sheet.id,
        name: (sheet as SheetImpl).rawName,
        cells,
        rowOrder,
        colOrder,
        config,
        rowCount: sheet.rowCount,
        colCount: sheet.colCount,
      });
    }

    return {
      sheets,
      // (the ASTs are copied: a sheet rename edits a name's AST in place)
      names: Array.from(this.names.values(), (entry) => ({ ...entry, ast: entry.ast && cloneStableAst(entry.ast) })),
      activeSheetId: this.activeSheetId,
      selection: { ...this.selection },
    };
  }

  /**
   * Restore workbook state from a snapshot
   */
  private restoreSnapshot(snapshot: WorkbookSnapshot): void {
    // Comments are not part of the undo timeline — capture them before the
    // rebuild so an unrelated undo/redo never drops a comment.
    const preservedComments = new Map<string, SheetCommentThread[]>();
    for (const [id, sheet] of this.sheets) {
      preservedComments.set(id, sheet.comments.toJSON());
    }

    // Clear existing sheets
    this.sheets.clear();
    this.formulaSheetIds.clear();

    // Restore sheets
    for (const [sheetId, sheetSnapshot] of snapshot.sheets.entries()) {
      const sheet = new SheetImpl(sheetSnapshot.id, sheetSnapshot.name, sheetSnapshot.config);
      sheet.rowCount = sheetSnapshot.rowCount;
      sheet.colCount = sheetSnapshot.colCount;

      // Restore order maps first so cell keys resolve to indices correctly.
      sheet.replaceOrderMaps(sheetSnapshot.rowOrder, sheetSnapshot.colOrder);

      // Restore cells (keys are already stable from the snapshot)
      for (const [key, cell] of sheetSnapshot.cells.entries()) {
        sheet.cells.set(key, { ...cell });
      }

      // Carry comments across the rebuild (see note above).
      const restoredComments = preservedComments.get(sheetId);
      if (restoredComments) sheet.comments.loadJSON(restoredComments);
      this.wireCommentListener(sheet);
      this.attachStructureListenerIfNeeded(sheet);

      this.sheets.set(sheetId, sheet);
    }
    this.normaliseSheetNames();

    // Restore the defined names (their ASTs hold ids and sheet names, which are back as they were)
    this.names.clear();
    for (const entry of snapshot.names) this.names.set({ ...entry, ast: entry.ast && cloneStableAst(entry.ast) });
    this.refreshNameTexts();

    // Restore active sheet
    this.activeSheetId = snapshot.activeSheetId;

    // Restore selection
    this.selection = { ...snapshot.selection };

    // Rebuild formula graph. Prefer existing stable AST; parse + upgrade if absent.
    this.formulaGraph = new FormulaGraphImpl();
    this.spillIndexes.clear(); // spill overlay is derived; re-evaluation rebuilds it
    const resolver = this.buildSheetResolver();
    for (const [sheetId, sheet] of this.sheets.entries()) {
      for (const [row, col, cell] of sheet.entries()) {
        if ((!cell.formula && !cell.formulaAst) || cell.cachedOnly) continue;
        let ast = cell.formulaAst;
        if (!ast && cell.formula) {
          const parsed = this.formulaParser.parse(cell.formula, row, col);
          if (parsed.error) continue;
          ast = toStableAst(parsed.ast, resolver, sheet, row, col);
          cell.formulaAst = ast;
        }
        if (!ast) continue;
        const cellKey = this.graphKey(sheetId, row, col);
        const { deps, volatile } = this.formulaDependencies(ast, sheetId);
        this.formulaGraph.addFormula(cellKey, cell.formula ?? '', deps, volatile);
      }
    }

    // Recalculate all formulas
    for (const [sheetId, sheet] of this.sheets.entries()) {
      for (const [row, col, cell] of sheet.entries()) {
        if (cell.formula) {
          this.evaluateFormula(sheetId, row, col);
        }
      }
    }
    
    // Emit change events
    this.events.emit('workbookChange', {});
    this.events.emit('sheetChange', { sheetId: this.activeSheetId });
    this.events.emit('cellSelection', { selection: this.selection });
  }

  /**
   * Record current state for undo
   */
  recordHistory(): void {
    this.pushHistory(false);
  }

  /**
   * `coalesce` marks a plain cell edit (setCellValue/setFormula): a run of those
   * in one synchronous task shares the snapshot taken before the first. Any
   * other operation (merge, sort, structure…) always gets its own snapshot.
   */
  private pushHistory(coalesce: boolean): void {
    if (this.isUndoing || this.isRedoing) {
      return; // Don't record history during undo/redo operations
    }
    // Collab mode uses Y.UndoManager (in the collab handle) to track local
    // mutations through Y operations — those broadcast naturally. Skip the
    // snapshot stack entirely so it doesn't double-undo or diverge.
    if (this.collabHandle) return;

    // Coalesce a run of edits made in one synchronous task (an unbatched loop
    // of setCellValue/setFormula, a paste, a fill) into a single undo step.
    // The snapshot taken by the first edit already holds the state before the
    // whole run; re-snapshotting per edit made such loops quadratic.
    if (coalesce && this.historyCoalescing) {
      this.redoStack = [];
      return;
    }
    this.historyCoalescing = coalesce;
    if (coalesce) {
      queueMicrotask(() => {
        this.historyCoalescing = false;
      });
    }

    const snapshot = this.createSnapshot();
    this.undoStack.push(snapshot);

    // Limit history size
    if (this.undoStack.length > this.maxHistorySize) {
      this.undoStack.shift();
    }

    // Clear redo stack when new action is performed
    this.redoStack = [];
  }

  /**
   * Undo the last operation
   */
  undo(): boolean {
    if (this.collabHandle) {
      // Route through Y.UndoManager — its inverse op flows through ydoc
      // .on('update') with origin === undoManager, which the binding's
      // dispatcher broadcasts AND reloads the local workbook from Y.
      const stackItem = this.collabHandle.undoManager.undo();
      return stackItem !== null;
    }
    if (this.undoStack.length === 0) {
      return false;
    }

    this.historyCoalescing = false; // the next edit after an undo starts a new step
    // Save current state to redo stack
    const currentSnapshot = this.createSnapshot();
    this.redoStack.push(currentSnapshot);

    // Restore previous state
    const previousSnapshot = this.undoStack.pop()!;
    this.isUndoing = true;
    try {
      this.restoreSnapshot(previousSnapshot);
    } finally {
      this.isUndoing = false;
    }

    return true;
  }

  /**
   * Redo the last undone operation
   */
  redo(): boolean {
    if (this.collabHandle) {
      const stackItem = this.collabHandle.undoManager.redo();
      return stackItem !== null;
    }
    if (this.redoStack.length === 0) {
      return false;
    }

    this.historyCoalescing = false;
    // Save current state to undo stack
    const currentSnapshot = this.createSnapshot();
    this.undoStack.push(currentSnapshot);

    // Restore next state
    const nextSnapshot = this.redoStack.pop()!;
    this.isRedoing = true;
    try {
      this.restoreSnapshot(nextSnapshot);
    } finally {
      this.isRedoing = false;
    }

    return true;
  }

  /**
   * Check if undo is available
   */
  canUndo(): boolean {
    if (this.collabHandle) return this.collabHandle.undoManager.canUndo();
    return this.undoStack.length > 0;
  }

  /**
   * Check if redo is available
   */
  canRedo(): boolean {
    if (this.collabHandle) return this.collabHandle.undoManager.canRedo();
    return this.redoStack.length > 0;
  }

  // ============================================
  // Data Serialization Methods
  // ============================================

  /**
   * Get complete workbook data for serialization
   */
  getData(): import('./types').WorkbookData {
    // Serialize style pool
    const stylePool: Record<string, import('./types').CellStyle> = {};
    for (const [styleId, style] of this.stylePool.getAllStyles()) {
      stylePool[styleId] = style;
    }

    // Serialize format pool
    const formatPool: Record<string, import('./types').CellFormat> = {};
    for (const [formatId, format] of this.formatPool.getAllFormats()) {
      formatPool[formatId] = format;
    }

    // Serialize sheets in the stable-ID wire format (phase 2a.6).
    const sheets: import('./types').SheetData[] = [];
    for (const sheet of this.sheets.values()) {
      // Cells: emit stable keys directly. The accompanying rowOrder/colOrder
      // entries below let consumers reconstruct numeric layout.
      const cells: Array<{ key: string; cell: import('./types').Cell }> = [];
      for (const [row, col, cell] of sheet.entries()) {
        const rowId = sheet.getRowId(row);
        const colId = sheet.getColId(col);
        if (!rowId || !colId) continue; // unreachable: entries() only yields cells with IDs
        cells.push({ key: `${rowId}:${colId}`, cell });
      }

      const orderSnapshot = sheet.snapshotOrderMaps();
      const rowOrder = Array.from(orderSnapshot.rowOrder.entries());
      const colOrder = Array.from(orderSnapshot.colOrder.entries());

      const config = {
        defaultRowHeight: sheet.config.defaultRowHeight,
        defaultColWidth: sheet.config.defaultColWidth,
        // Row/col config entries already use stable IDs internally — pass
        // them through directly.
        rowHeights: sheet.config.rowHeights
          ? Array.from(sheet.config.rowHeights.entries()) as Array<[string, number]>
          : undefined,
        colWidths: sheet.config.colWidths
          ? Array.from(sheet.config.colWidths.entries()) as Array<[string, number]>
          : undefined,
        colStyles: sheet.config.colStyles
          ? Array.from(sheet.config.colStyles.entries()) as Array<[string, import('./types').LineFormat]>
          : undefined,
        rowStyles: sheet.config.rowStyles
          ? Array.from(sheet.config.rowStyles.entries()) as Array<[string, import('./types').LineFormat]>
          : undefined,
        hiddenRows: sheet.config.hiddenRows
          ? Array.from(sheet.config.hiddenRows) as string[]
          : undefined,
        hiddenCols: sheet.config.hiddenCols
          ? Array.from(sheet.config.hiddenCols) as string[]
          : undefined,
        frozenRows: sheet.config.frozenRows,
        frozenCols: sheet.config.frozenCols,
        showGridLines: sheet.config.showGridLines,
        visibility: sheet.config.visibility,
        tabColor: sheet.config.tabColor,
        zoom: sheet.config.zoom,
        rtl: sheet.config.rtl,
        sortOrder: sheet.config.sortOrder,
        filters: sheet.config.filters
          ? Array.from(sheet.config.filters.entries()) as Array<[string, import('./types').ColumnFilter]>
          : undefined,
        mergedRegions: sheet.config.mergedRegions
          ? sheet.config.mergedRegions.map((r) => ({ ...r }))
          : undefined,
        autoFilter: sheet.config.autoFilter ? { ...sheet.config.autoFilter } : undefined,
        sortRegion: sheet.config.sortRegion ? { ...sheet.config.sortRegion } : undefined,
        sortExtra: sanitizeSortExtra(sheet.config.sortExtra),
        opaque: sheet.config.opaque,
        objects: sheet.config.objects,
        objectsRest: sheet.config.objectsRest,
        keptHeirs: sheet.config.keptHeirs ? Array.from(sheet.config.keptHeirs.entries()).map(([k, v]) => [k, { ...v }] as [string, LineHeirs]) : undefined,
        cfRules: sheet.config.cfRules,
        dvRules: sheet.config.dvRules,
        dvSettings: sheet.config.dvSettings,
      };

      const threads = sheet.comments.toJSON();

      sheets.push({
        id: sheet.id,
        name: sheet.name,
        cells,
        rowOrder,
        colOrder,
        config,
        rowCount: sheet.rowCount,
        colCount: sheet.colCount,
        threads: threads.length > 0 ? threads : undefined,
      });
    }

    return {
      id: this.id,
      name: this.name,
      activeSheetId: this.activeSheetId,
      defaultRowHeight: this.defaultRowHeight,
      defaultColWidth: this.defaultColWidth,
      stylePool,
      formatPool,
      sheets,
      selection: { ...this.selection },
      date1904: this.date1904 ? true : undefined,
      calcSettings: this.calcSettings ? { ...this.calcSettings } : undefined,
      names: this.names.size > 0 ? this.sortedNames().map((entry) => this.dataOf(entry)) : undefined,
      opaque: this.opaque,
      opaqueParts: this.opaqueParts.size > 0 ? [...this.opaqueParts.values()] : undefined,
    };
  }

  /**
   * Set complete workbook data from serialized data
   */
  setData(data: import('./types').WorkbookData, options: { keepCachedValues?: boolean; keepOpaqueParts?: boolean } = {}): void {
    runToEnd(this.loadSteps(data, options));
  }

  /**
   * @internal The editor's open (`importFromXlsx`): builds `data` into a workbook of its own, in slices (`pace`: the page keeps painting and a throw from `pace.resumed` stops it), and
   * leaves this one as it is, so a cancel or a failure changes nothing. `_adoptStaged` then makes this workbook that one in one step. The result is what `setData(data, options)`
   * would have made (the same code runs; a test compares the two). With `consumeData` the cells of `data` are taken into the new sheets as they are (not copied) and let go from `data`, so the build holds
   * the cells once, not twice: the editor's open says it, as the data is its own.
   */
  async _loadStaged(data: import('./types').WorkbookData, options: { keepCachedValues?: boolean; consumeData?: boolean; prebuilt?: ReadonlyMap<string, SheetImpl> }, pace: Pace, meter?: { done: number }): Promise<WorkbookImpl> {
    const staged = new WorkbookImpl(this.id, this.name);
    staged.circularReferenceMode = this.circularReferenceMode;
    await runPaced(staged.loadSteps(data, options, meter), pace);
    return staged;
  }

  /**
   * @internal Makes this workbook what `staged` (from `_loadStaged`) is, as `setData` would have left it: the sheets, the formula graph, the names, the pools and the document's settings are
   * taken over, the undo history is cleared, the sheets are wired to this workbook (their listeners were the staged workbook's) and the changes are announced. `staged` is not used again.
   */
  _adoptStaged(staged: WorkbookImpl): void {
    this.sheets = staged.sheets;
    this.formulaSheetIds.clear();
    this.names.replaceWith(staged.names);
    this.formulaGraph = staged.formulaGraph;
    this.spillIndexes = staged.spillIndexes;
    this.spillSeeds = staged.spillSeeds;
    this.circularSeen = [];
    this.stylePool.clear();
    (this.stylePool as StylePool).load(Object.fromEntries(staged.stylePool.getAllStyles()));
    (this.formatPool as FormatPool).load(Object.fromEntries(staged.formatPool.getAllFormats()));
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.id = staged.id;
    this.name = staged.name;
    this.activeSheetId = staged.activeSheetId;
    this.defaultRowHeight = staged.defaultRowHeight;
    this.defaultColWidth = staged.defaultColWidth;
    this.date1904 = staged.date1904;
    this.calcSettings = staged.calcSettings;
    this.opaque = staged.opaque;
    this.keptGeneration++;
    this.opaqueParts = staged.opaqueParts;
    this.claimedNames = staged.claimedNames;
    for (const sheet of this.sheets.values()) {
      this.attachStructureListenerIfNeeded(sheet as SheetImpl);
      this.wireCommentListener(sheet as SheetImpl);
    }
    this.events.emit('workbookChange', {});
    this.events.emit('sheetChange', { sheetId: this.activeSheetId });
    this.events.emit('cellSelection', { selection: this.selection });
  }

  /**
   * `setData` as work that can pause (`slices.ts`): the same code, with a `yield` in the loops that grow with the cells, so the editor's open runs it in slices (on a
   * workbook of its own, `_loadStaged`) and `setData` runs it to the end.
   */
  private *loadSteps(data: import('./types').WorkbookData, options: { keepCachedValues?: boolean; keepOpaqueParts?: boolean; consumeData?: boolean; prebuilt?: ReadonlyMap<string, SheetImpl> }, meter?: { done: number }): Steps {
    // Clear existing state
    this.sheets.clear();
    this.formulaSheetIds.clear();
    this.names.clear();
    this.formulaGraph = new FormulaGraphImpl();
    this.spillIndexes.clear();
    this.stylePool.clear();
    this.undoStack.length = 0;
    this.redoStack.length = 0;

    // Restore workbook metadata
    this.id = data.id;
    this.name = data.name;
    this.activeSheetId = data.activeSheetId;
    this.defaultRowHeight = sanitizeSize(data.defaultRowHeight) ?? 20;
    this.defaultColWidth = sanitizeSize(data.defaultColWidth) ?? 100;
    this.date1904 = data.date1904 === true;
    this.calcSettings = sanitizeCalcSettings(data.calcSettings);
    // What is kept as written: the graph is rebuilt from whatever the data holds, and the parts' bytes are the data's (a document read back
    // from a shared room brings none: the parts arrive verified and are added as they do, so the ones already held are kept for it)
    this.opaque = sanitizeWorkbookOpaque(data.opaque);
    this.keptGeneration++;
    if (options.keepOpaqueParts !== true || data.opaqueParts !== undefined) {
      this.opaqueParts = new Map();
      for (const part of data.opaqueParts ?? []) this.addOpaquePart(part);
    }

    // Restore selection if provided
    if (data.selection) {
      this.selection = { ...data.selection };
    }

    // Restore the whole style pool in one pass. (Setting entries one at a time
    // via setStyles replaces the entire map each call, collapsing the pool to a
    // single style and leaving every other cell's styleId unresolved.)
    (this.stylePool as StylePool).load(data.stylePool);

    // Restore format pool (if present - for backward compatibility)
    if (data.formatPool) {
      (this.formatPool as FormatPool).load(data.formatPool);
    }

    // Restore sheets. Accept two wire formats:
    //   1. Stable form  — rowOrder/colOrder present; cell keys are stable.
    //      Produced by getData(). Pass-through with no translation.
    //   2. Legacy form  — no rowOrder; cell keys are numeric "r:c". Convenient
    //      for hand- or AI-authored JSON. We materialize stable IDs as we
    //      load.
    // A document, a file or two peers adding or renaming at once can hold one name twice: `normaliseSheetNames` (below) gives the later
    // sheet in the order ` (2)`, ` (3)`, ... the same way on every peer.
    for (const sheetData of data.sheets) {
      const useStable = !!(sheetData.rowOrder || sheetData.colOrder);
      // (a saved document or a peer can carry a name that is not a string: it becomes the default name, then is made unique like any other)
      const sheetName = typeof sheetData.name === 'string' ? sheetData.name : 'Sheet';

      // 1. Create the sheet with only the config fields that don't need ID
      //    translation. The rest are filled in below.
      const sheet = new SheetImpl(sheetData.id, sheetName, {
        defaultRowHeight: sanitizeSize(sheetData.config.defaultRowHeight),
        defaultColWidth: sanitizeSize(sheetData.config.defaultColWidth),
        showGridLines: sheetData.config.showGridLines,
        // (a file, a peer or a saved document may carry anything: what is not a valid state, colour or zoom is left out)
        visibility: sanitizeVisibility(sheetData.config.visibility) === 'visible' ? undefined : sanitizeVisibility(sheetData.config.visibility),
        tabColor: sanitizeTabColor(sheetData.config.tabColor),
        zoom: sanitizeZoom(sheetData.config.zoom),
        rtl: sheetData.config.rtl === true ? true : undefined,
        sortOrder: sanitizeSortOrder(sheetData.config.sortOrder),
      });
      // (a count is a whole number up to Excel's limits, whoever wrote it; the frozen counts stay below it)
      sheet.rowCount = sanitizeRowCount(sheetData.rowCount) ?? 1000;
      sheet.colCount = sanitizeColCount(sheetData.colCount) ?? 100;
      sheet.config.frozenRows = sanitizeFrozen(sheetData.config.frozenRows, sheet.rowCount);
      sheet.config.frozenCols = sanitizeFrozen(sheetData.config.frozenCols, sheet.colCount);

      // 2. Populate the order maps. In stable form they're explicit; in
      //    legacy form they get materialized below as cells load.
      if (useStable) {
        const rowOrder = new Map(sheetData.rowOrder ?? []);
        const colOrder = new Map(sheetData.colOrder ?? []);
        sheet.replaceOrderMaps(rowOrder, colOrder);
      }

      // 3. Restore cells (`prebuilt`: the editor's open built this sheet's cells as they came, in a sheet of their own, with the ids of the rows and columns: they are taken as they are).
      let restored = 0;
      const at = { row: 0, col: 0 };
      const given = sheetData.cells;
      const prebuilt = options.prebuilt?.get(sheetData.id);
      if (prebuilt !== undefined) {
        sheet.adoptCells(prebuilt);
        if (meter) meter.done += sheet.cells.size;
      }
      for (const [index, entry] of given.entries()) {
        if (++restored % SLICE_CELLS === 0) {
          if (meter) meter.done += SLICE_CELLS;
          yield;
        }
        const { key, cell } = entry;
        // (`consumeData`: the data is the caller's to give up, as the editor's open gives it: each cell is taken into the sheet itself and its entry let go, so the data and the sheet are not held whole together)
        let cellToStore = cell;
        if (options.consumeData === true) (given as Array<unknown>)[index] = undefined;
        else cellToStore = { ...cell };
        // (a link is rebuilt: a peer or a saved document can hold anything there)
        if ('hyperlink' in cellToStore) {
          const link = sanitizeHyperlink(cellToStore.hyperlink);
          if (link === undefined) delete cellToStore.hyperlink;
          else cellToStore.hyperlink = link;
        }
        if ('format' in cellToStore && cellToStore.format && !cellToStore.formatId) {
          const cleanedFormat = this.cleanFormat(cellToStore.format as CellFormat);
          const formatId = this.formatPool.getOrCreate(cleanedFormat);
          cellToStore.formatId = formatId;
          delete (cellToStore as Partial<Cell> & { format?: CellFormat }).format;
        }

        let stableKey: string;
        if (useStable) {
          stableKey = key; // already "rowId:colId"
        } else {
          parseCellKeyInto(key, at);
          if (!Number.isFinite(at.row) || !Number.isFinite(at.col)) continue;
          stableKey = getStableCellKey(sheet.ensureRowId(at.row), sheet.ensureColId(at.col));
        }
        sheet.cells.set(stableKey, cellToStore);
      }

      // 4. Restore ID-keyed config — stable input pass-through; legacy
      //    input gets ensureRowId/ensureColId.
      if (sheetData.config.rowHeights) {
        sheet.config.rowHeights = new Map();
        for (const [key, h] of sheetData.config.rowHeights) {
          const rowId = useStable ? (key as string) : sheet.ensureRowId(key as number);
          const height = sanitizeSize(h);
          if (height !== undefined) sheet.config.rowHeights.set(rowId, height);
        }
      }
      if (sheetData.config.colWidths) {
        sheet.config.colWidths = new Map();
        for (const [key, w] of sheetData.config.colWidths) {
          const colId = useStable ? (key as string) : sheet.ensureColId(key as number);
          const width = sanitizeSize(w);
          if (width !== undefined) sheet.config.colWidths.set(colId, width);
        }
      }
      if (sheetData.config.colStyles) {
        sheet.config.colStyles = new Map();
        for (const [key, format] of sheetData.config.colStyles) {
          const clean = sanitizeLineFormat(format);
          if (!clean || (useStable && !isLineId(key))) continue;
          sheet.config.colStyles.set(useStable ? (key as string) : sheet.ensureColId(key as number), clean);
        }
      }
      if (sheetData.config.rowStyles) {
        sheet.config.rowStyles = new Map();
        for (const [key, format] of sheetData.config.rowStyles) {
          const clean = sanitizeLineFormat(format);
          if (!clean || (useStable && !isLineId(key))) continue;
          sheet.config.rowStyles.set(useStable ? (key as string) : sheet.ensureRowId(key as number), clean);
        }
      }
      if (sheetData.config.hiddenRows) {
        sheet.config.hiddenRows = new Set();
        for (const key of sheetData.config.hiddenRows) {
          const rowId = useStable ? (key as string) : sheet.ensureRowId(key as number);
          sheet.config.hiddenRows.add(rowId);
        }
      }
      if (sheetData.config.hiddenCols) {
        sheet.config.hiddenCols = new Set();
        for (const key of sheetData.config.hiddenCols) {
          const colId = useStable ? (key as string) : sheet.ensureColId(key as number);
          sheet.config.hiddenCols.add(colId);
        }
      }
      if (sheetData.config.filters) {
        sheet.config.filters = new Map();
        for (const [key, filter] of sheetData.config.filters) {
          const colId = useStable ? (key as string) : sheet.ensureColId(key as number);
          // (a filter from a file, a peer or a saved document is rebuilt: only valid criteria come in)
          const clean = sanitizeColumnFilter(filter);
          if (clean !== undefined) sheet.config.filters.set(colId, clean);
        }
      }
      // what the sheet keeps as written (anchored by stable ids in any case)
      sheet.config.opaque = sanitizeSheetOpaque(sheetData.config.opaque);
      sheet.config.objects = sanitizeSheetObjects(sheetData.config.objects);
      sheet.config.objectsRest = restCount(sheetData.config.objectsRest);
      sheet.config.keptHeirs = sanitizeHeirs(sheetData.config.keptHeirs);
      // (the rules of a document, a peer or a file are rebuilt: only valid ones come in, within the caps of a sheet)
      sheet.config.cfRules = sanitizeCfRules(sheetData.config.cfRules);
      sheet.config.dvRules = sanitizeDvRules(sheetData.config.dvRules);
      sheet.config.dvSettings = sanitizeDvSettings(sheetData.config.dvSettings);
      // the range of the filter and of the sort (stable ids in any case)
      sheet.config.autoFilter = sanitizeRegion(sheetData.config.autoFilter);
      sheet.config.sortRegion = sanitizePlainRegion(sheetData.config.sortRegion);
      sheet.config.sortExtra = sheet.config.sortRegion ? sanitizeSortExtra(sheetData.config.sortExtra) : undefined;
      // Merged regions are always stored by stable ID — pass through directly.
      if (sheetData.config.mergedRegions) {
        sheet.config.mergedRegions = sheetData.config.mergedRegions.map((r) => ({ ...r }));
      }

      sheet.comments.loadJSON(sheetData.threads);

      this.sheets.set(sheetData.id, sheet);
    }
    this.normaliseSheetNames();

    // Defensive: activeSheetId must resolve to a real sheet. A collab race
    // (e.g. a sheet-delete update arriving before the meta update) could
    // otherwise leave it dangling and crash getSheet().
    if (!this.sheets.has(this.activeSheetId)) {
      const first = this.sheets.keys().next().value;
      if (first) this.activeSheetId = first;
    }
    // A workbook always has a sheet to show: when every sheet is hidden (a file, or two peers hiding different sheets at once) the first
    // is shown again, and the active sheet is never a hidden one.
    if (this.sheets.size > 0 && this.getVisibleSheetIds().length === 0) {
      const first = this.sheets.values().next().value as SheetImpl;
      first.config.visibility = undefined;
    }
    if (!this.isSheetVisible(this.activeSheetId)) this.activeSheetId = this.getVisibleSheetIds()[0] ?? this.activeSheetId;

    // The defined names (after the sheets: a name is local to one, and its references are bound to their ids)
    this.loadNames(data.names);

    // Re-attach structure listeners. setData replaces every SheetImpl instance,
    // so the listeners are gone — without this, a structural edit (insert/delete
    // row/col) after a load stops recalculating dependent formulas, and (in
    // collab) a peer's structural mutations stop mirroring.
    for (const sheet of this.sheets.values()) {
      this.attachStructureListenerIfNeeded(sheet as SheetImpl);
    }

    // Wire comment-change listeners — setData replaces every SheetImpl, so
    // any listeners installed earlier are gone. Always wired (not collab-
    // gated): they emit `commentChange` for the UI and mirror to the Y.Doc
    // only when collab is attached.
    for (const sheet of this.sheets.values()) {
      this.wireCommentListener(sheet as SheetImpl);
    }

    // Rebuild formula graph and evaluate formulas
    yield* this.rebuildFormulaGraphSteps(options.keepCachedValues === true);

    // Emit change events
    this.events.emit('workbookChange', {});
    this.events.emit('sheetChange', { sheetId: this.activeSheetId });
    this.events.emit('cellSelection', { selection: this.selection });
  }

  /**
   * Clean up format object to only include properties relevant to the format type
   */
  private cleanFormat(format: CellFormat): CellFormat {
    if (!format.type) {
      return format;
    }

    const cleaned: CellFormat = { type: format.type };

    switch (format.type) {
      case 'number':
        cleaned.decimalPlaces = format.decimalPlaces;
        cleaned.useThousandsSeparator = format.useThousandsSeparator;
        cleaned.negativeFormat = format.negativeFormat;
        break;

      case 'currency':
        cleaned.decimalPlaces = format.decimalPlaces;
        cleaned.currencyCode = format.currencyCode;
        cleaned.currencySymbolPosition = format.currencySymbolPosition;
        cleaned.negativeFormat = format.negativeFormat;
        break;

      case 'accounting':
        cleaned.decimalPlaces = format.decimalPlaces;
        cleaned.currencyCode = format.currencyCode;
        cleaned.negativeFormat = format.negativeFormat;
        break;

      case 'percentage':
        cleaned.decimalPlaces = format.decimalPlaces;
        break;

      case 'scientific':
        cleaned.decimalPlaces = format.decimalPlaces;
        break;

      case 'fraction':
        cleaned.fractionType = format.fractionType;
        break;

      case 'date':
        cleaned.dateFormat = format.dateFormat;
        break;

      case 'time':
        cleaned.timeFormat = format.timeFormat;
        break;

      case 'datetime':
        cleaned.dateFormat = format.dateFormat;
        cleaned.timeFormat = format.timeFormat;
        break;

      case 'duration':
        cleaned.durationFormat = format.durationFormat;
        break;

      case 'custom':
        cleaned.pattern = format.pattern;
        break;

      case 'text':
      default:
        // Text format doesn't need additional properties
        break;
    }

    return cleaned;
  }

  /**
   * Rebuild formula graph from current cells and evaluate all formulas
   */
  private *rebuildFormulaGraphSteps(keepCachedValues: boolean): Steps {
    const resolver = this.buildSheetResolver();
    // With `keepCachedValues` (an imported file) a formula that has a saved result keeps it and is marked clean: it is
    // recalculated when a precedent changes, not on load. Volatile formulas and array/spill anchors are still evaluated
    // (a volatile result is stale by nature; the spill overlay exists only by evaluating its anchor), after every node is registered.
    const evaluateNow: Array<[string, number, number]> = [];
    // (a cell costs a turn of the loop, a formula that is parsed and registered about sixteen: the slice is cut by that weight)
    let weight = 0;
    for (const [sheetId, sheet] of this.sheets.entries()) {
      // (a sheet whose store never took a formula has nothing to register: the flag is never stale-low, see `CellMap.maybeFormulas`)
      if (!(sheet as SheetImpl).cells.maybeFormulas) continue;
      for (const [row, col, cell] of sheet.entries()) {
        if ((weight += 1) >= SLICE_CELLS) {
          weight = 0;
          yield;
        }
        // a cached-only formula has no AST and no graph node: its saved result is its value
        if ((!cell.formula && !cell.formulaAst) || cell.cachedOnly) continue;
        weight += 15;
        let ast = cell.formulaAst;
        if (!ast && cell.formula) {
          const parsed = this.formulaParser.parse(cell.formula, row, col);
          if (parsed.error) continue;
          ast = toStableAst(parsed.ast, resolver, sheet, row, col);
          cell.formulaAst = ast;
        }
        if (!ast) continue;
        const cellKey = this.graphKey(sheetId, row, col);
        const { deps, volatile } = this.formulaDependencies(ast, sheetId);
        this.formulaGraph.addFormula(cellKey, cell.formula ?? '', deps, volatile);
        // (a one-cell array formula is a plain formula here: its saved result is its value)
        const spills = cell.arraySpan !== undefined && cell.arraySpan.rows * cell.arraySpan.cols > 1;
        if (keepCachedValues && !volatile && !spills && cell.value != null) {
          this.formulaGraph.markClean(cellKey, cell.value);
        } else {
          evaluateNow.push([sheetId, row, col]);
        }
      }
    }
    this.circularSeen = [];
    let evaluated = 0;
    for (const [sheetId, row, col] of evaluateNow) {
      if (++evaluated % (SLICE_CELLS / 16) === 0) yield;
      this.evaluateFormula(sheetId, row, col);
    }
    // (a cycle on load settles like one met by a full recalculation: the cells on it take the circular value, 0 by default)
    this.settleCircularMarkers();
  }

  // ============================================
  // Sorting Methods
  // ============================================

  /**
   * Set the sort order for a sheet
   * @param sortOrder Sort order to apply
   * @param sheetId Target sheet ID (defaults to active sheet)
   */
  setSortOrder(sortOrder: SortOrder[], sheetId?: string): void {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    if (sheet) {
      // Record history before making changes
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.setSortOrder(sortOrder);
    }
  }

  /**
   * Get the sort order for a sheet
   * @param sheetId Target sheet ID (defaults to active sheet)
   * @returns Current sort order
   */
  getSortOrder(sheetId?: string): SortOrder[] {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    return sheet ? sheet.getSortOrder() : [];
  }

  /**
   * Clear sorting for a sheet
   * @param sheetId Target sheet ID (defaults to active sheet)
   */
  clearSort(sheetId?: string): void {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    if (sheet) {
      // Record history before making changes
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.clearSort();
    }
  }

  /**
   * Sort the sheet data according to current sort order
   * @param sheetId Target sheet ID (defaults to active sheet)
   */
  sortSheet(sheetId?: string): void {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    if (sheet) {
      // Sorting permutes rows; a merged region's corners would scatter.
      // Refuse the sort while any merged region exists (matches Excel/Sheets).
      if (sheet.getMergedRegions().length > 0) return;
      const sortOrder = sheet.getSortOrder();
      if (sortOrder.length > 0) {
        // Record history before sorting
        if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
          this.recordHistory();
        }

        // (in a room the order maps and the places of the kept ranges that a sort writes are one transaction)
        const sort = (): void => SortManager.sortRows(sheet, sortOrder);
        if (this.collabHandle && !this.isApplyingRemoteChange) this.collabHandle.ydoc.transact(sort);
        else sort();
        // Sorting reorders the data rows, so any formula that references into the
        // sorted range must recompute (SortManager fires notifyStructureChange
        // with affectsFormulas=false — cosmetic-vs-reindex is ambiguous for a
        // permute, so recalc here explicitly, matching delete/rename-sheet).
        if (!this.isApplyingRemoteChange) this.recalculateAllFormulas();
      }
    }
  }

  // ============================================
  // Filtering Methods
  // ============================================

  /**
   * Set a filter for a column
   * @param column Column index
   * @param filter Filter configuration
   * @param sheetId Target sheet ID (defaults to active sheet)
   */
  setFilter(column: number, filter: import('./types').ColumnFilter, sheetId?: string): void {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    if (sheet) {
      // Record history before making changes
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.setFilter(column, filter);
    }
  }

  /**
   * Clear filter for a specific column
   * @param column Column index
   * @param sheetId Target sheet ID (defaults to active sheet)
   */
  clearFilter(column: number, sheetId?: string): void {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    if (sheet) {
      // Record history before making changes
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.clearFilter(column);
    }
  }

  /**
   * Get all active filters for a sheet
   * @param sheetId Target sheet ID (defaults to active sheet)
   * @returns Map of column -> filter
   */
  getFilters(sheetId?: string): Map<number, import('./types').ColumnFilter> {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    return sheet ? sheet.getFilters() : new Map();
  }

  /**
   * Clear all filters for a sheet
   * @param sheetId Target sheet ID (defaults to active sheet)
   */
  clearAllFilters(sheetId?: string): void {
    const targetSheetId = sheetId ?? this.activeSheetId;
    const sheet = this.sheets.get(targetSheetId);
    if (sheet) {
      // Record history before making changes
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.clearAllFilters();
    }
  }

  // ============================================
  // Merged cells
  // ============================================

  /** Merge a range of cells into a single region (records history). */
  mergeCells(range: Range, sheetId?: string): void {
    const sheet = this.sheets.get(sheetId ?? this.activeSheetId);
    if (sheet) {
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.mergeCells(range);
    }
  }

  /**
   * Merge many ranges of a sheet as `mergeCells` would one after the other (same regions, same cleared cells), in O(n log^2 n) and
   * with one change notification. Records one history step, unless `history` is false (a load, which has no history of its own to
   * undo).
   */
  mergeCellsBulk(ranges: readonly Range[], sheetId?: string, options: { history?: boolean } = {}): void {
    const sheet = this.sheets.get(sheetId ?? this.activeSheetId);
    if (!sheet) return;
    if (options.history !== false && !this.isUndoing && !this.isRedoing && !this.isBatching) {
      this.recordHistory();
    }
    (sheet as SheetImpl).mergeCellsBulk(ranges);
  }

  /**
   * Add the comment threads of an imported file to a sheet (see `importThreadsOfSheets`).
   */
  importThreads(sheetId: string, entries: ThreadEntries): ThreadsLeftOut {
    return this.importThreadsOfSheets([{ sheetId, entries }]);
  }

  /**
   * Add the comment threads of an imported file to its sheets, each at its cell (0-based `row`, `col`; the sheet gets row and column ids
   * there). A load: no history step, no `commentEvent` (these are not the user's own comments); the threads are mirrored to collab and the
   * UI told once a sheet. In a shared workbook the file adds, over all its sheets, only what the limits of `comments.ts` leave room for after
   * the threads the shared state holds (every peer reloads the whole of it on each change): what was left out is returned, so the importer
   * can report it. `replacesRoom` (a file open: the room's document is replaced by this workbook's, `_mirrorLoadToRoom`): what the room held
   * is not counted, only the file's own threads are, from nothing. A thread of a sheet the room does not hold is not written here
   * (the replacement writes it with its sheet).
   */
  importThreadsOfSheets(sheets: ReadonlyArray<{ sheetId: string; entries: ThreadEntries }>, options: { replacesRoom?: boolean } = {}): ThreadsLeftOut {
    const held = this.collabHandle ? (options.replacesRoom === true ? sharedHolding([]) : sharedHolding(threadsOfRoomSheets(this.collabHandle.ydoc))) : undefined;
    const left = { threadsLeftOut: 0, commentsCut: 0 };
    for (const { sheetId, entries } of sheets) {
      const sheet = this.sheets.get(sheetId) as SheetImpl | undefined;
      if (!sheet || entries.length === 0) continue;
      let taken = entries;
      if (held) {
        const take = takeWithinSharedLimits(entries, held);
        taken = take.taken;
        left.threadsLeftOut += take.threadsLeftOut;
        left.commentsCut += take.commentsCut;
        const added = sharedHolding(taken.map((e) => e.thread));
        held.threads += added.threads;
        held.comments += added.comments;
        held.chars += added.chars;
      }
      const threads = taken.map(({ row, col, thread }) => ({ ...thread, anchor: { rowId: sheet.ensureRowId(row), colId: sheet.ensureColId(col) } }));
      sheet.comments.addImported(threads);
      this.mirrorThreads(sheetId, threads.map((t) => t.id));
      this.events.emit('commentChange', { sheetId });
    }
    return left;
  }

  /** Remove any merged regions intersecting the range (records history). */
  unmergeCells(range: Range, sheetId?: string): void {
    const sheet = this.sheets.get(sheetId ?? this.activeSheetId);
    if (sheet) {
      if (!this.isUndoing && !this.isRedoing && !this.isBatching) {
        this.recordHistory();
      }
      sheet.unmergeCells(range);
    }
  }

  // ============================================
  // Collaboration
  // ============================================

  /**
   * Attach a CollabProvider so this workbook's cells, structure, and styles
   * sync with peers via Yjs. The returned handle exposes the Y.Doc and
   * Awareness; the React layer reads it via getCollabHandle() to overlay
   * remote cell selections.
   *
   * Rejects with CollabBlockedError for a workbook the shared layout cannot
   * hold, and CollabSchemaVersionError for a room written by a newer client.
   *
   * Idempotent guard: throws if already attached.
   */
  async attachCollab(
    provider: import('@b32nio/spindle-shared').CollabProvider,
    identity: import('@b32nio/spindle-shared').CollabIdentity,
    options?: AttachCollabOptions,
  ): Promise<CollabHandle> {
    if (this.collabHandle) {
      throw new Error('Collaboration is already attached to this workbook.');
    }
    if (this.pendingAttach) {
      throw new Error('Collaboration is already being attached to this workbook.');
    }
    const blockers = getCollabBlockers(this.getData());
    if (blockers.length > 0) throw new CollabBlockedError(blockers);
    // detachCollab() aborts this controller, so an attach still connecting can
    // neither seed the room nor leave a live socket behind (rejects with AbortError).
    const abort = new AbortController();
    this.pendingAttach = abort;
    let handle: CollabHandle;
    try {
      handle = await attachCollabToWorkbook(this.getData(), this, provider, identity, {
        ...options,
        signal: abort.signal,
      });
    } finally {
      if (this.pendingAttach === abort) this.pendingAttach = null;
    }
    this.collabHandle = handle;
    // Wire structure-change listeners on every existing sheet so structural
    // mutations (insert rows/cols, height/width, hide, freeze, filter, sort)
    // flow into the Y.Doc. Sheets added later go through addSheet which calls
    // attachStructureListenerIfNeeded.
    for (const sheet of this.sheets.values()) {
      this.attachStructureListenerIfNeeded(sheet as SheetImpl);
    }
    this.events.emit('workbookChange', { action: 'attachCollab' });
    return handle;
  }

  /** Return the live collab handle, or null if not in collab mode. */
  getCollabHandle(): CollabHandle | null {
    return this.collabHandle;
  }

  /** Detach from the current collaboration session. */
  detachCollab(): void {
    this.pendingAttach?.abort();
    this.pendingAttach = null;
    if (!this.collabHandle) return;
    for (const sheet of this.sheets.values()) {
      (sheet as SheetImpl).__setStructureChangeListener(undefined);
    }
    this.collabHandle.detach();
    this.collabHandle = null;
    this.events.emit('workbookChange', { action: 'detachCollab' });
  }

  /**
   * Install our mirror handler as `sheet`'s structure-change listener iff
   * collab is currently attached. Called from attachCollab (for existing
   * sheets) and addSheet (for new ones).
   */
  private attachStructureListenerIfNeeded(sheet: SheetImpl): void {
    // (a workbook of thousands of empty sheets is not scanned cell by cell for a name on every add: only the sheets that held a formula are)
    sheet.cells.onFirstFormula = () => this.formulaSheetIds.add(sheet.id);
    if (sheet.cells.maybeFormulas) this.formulaSheetIds.add(sheet.id);
    sheet.__setStructureChangeListener((affectsFormulas, edit) =>
      this.onStructureChange(sheet, affectsFormulas, edit),
    );
    sheet.__setBeforeDeleteListener((edit) => {
      this.retargetRangeCorners(sheet, edit);
      this.recordKeptHeirs(sheet, edit);
    });
    sheet.__setRowsPermutedListener((rows) => this.keepKeptRangesInPlace(sheet.id, rows));
  }

  /**
   * A sort exchanged the ids of rows: a range of kept content is the place it names, not the rows that were there, so the ids at its corners are the ids now at those places.
   * The one edit of kept anchors (everything else only reads the order maps); in a room it is written in the transaction that carries the sort (a sort already writes the order
   * maps of its sheet whole, so two sorts at once are last writer's, as they are for the rows).
   */
  private keepKeptRangesInPlace(sheetId: string, rows: ReadonlyMap<string, string>): void {
    const changes = this.editKeptAnchors((anchors, own) => moveRowIds(anchors, own, sheetId, rows));
    // (the objects of the sheet that was sorted stay at their places too: the ids at their corners are the ids now at those places)
    const sorted = this.sheets.get(sheetId) as SheetImpl | undefined;
    const objects = sorted?.config.objects;
    if (sorted !== undefined && objects !== undefined) {
      const moved = moveObjectRowIds(objects, rows);
      if (moved !== objects) {
        sorted.config.objects = moved as SheetObject[];
        changes.movedObjects = { sheet: sorted, objects: moved.filter((o, i) => o !== objects[i]) };
      }
    }
    // (the rules of the sheet stay at their places too: the ids at their corners and their anchor are the ids now at those places, and so are the row ids inside their formulas, of any sheet's rules that read the rows
    // that were sorted: what a formula reads is the place it was written for, as what a range covers is. All in this transaction, so a peer never has the ranges moved and the formulas not)
    this.rewriteCfTrees((ast) => moveAstRowIds(ast, rows));
    const rules = sorted?.config.cfRules;
    if (sorted !== undefined && rules !== undefined) {
      const moved = moveCfRowIds(rules, rows);
      if (moved !== rules) {
        sorted.config.cfRules = moved as CfRule[];
        moved.forEach((r, i) => r !== rules[i] && this.notePendingCf(sorted, r));
      }
    }
    // (and the data validation rules of the sheet, the same way)
    const validations = sorted?.config.dvRules;
    if (sorted !== undefined && validations !== undefined) {
      const moved = moveCfRowIds(validations, rows);
      if (moved !== validations) {
        sorted.config.dvRules = moved as DvRule[];
        moved.forEach((r, i) => r !== validations[i] && this.notePendingDv(sorted, r));
      }
    }
    if (this.collabHandle && !this.isApplyingRemoteChange) {
      this.collabHandle.ydoc.transact(() => {
        this.writeKeptAnchors(changes);
        this.writePendingCf();
      });
    }
    this.clearPendingRules();
  }

  /**
   * Before a delete drops rows or columns: every corner of a range of kept content that is among them gets its heirs (`kept-heirs.ts`): the lines next to the deleted block, so the
   * corner is the first of them that stays, wherever the rows and columns are by then (an insert before it, a delete by another peer at the same moment). The range is not edited:
   * what it is now is worked out when it is read, from the order maps and these heirs, which is why two peers deleting next to each other end with the same ranges whatever the order they
   * arrive in. A range of which nothing stays is told and kept where the file had it. The heirs are written to the room with the delete (`onStructureChange` carries them in its
   * transaction, a key for each corner, so two peers' heirs never overwrite each other), and an undo takes the delete back, which makes the heirs unused.
   */
  private recordKeptHeirs(edited: SheetImpl, edit: StructuralEdit): void {
    if (edit.count <= 0) return;
    const axis: Axis = edit.axis;
    const rows = axis === 'row';
    const corners = new Set<string>();
    for (const sheet of this.sheets.values()) {
      const data = (sheet as SheetImpl).config.opaque;
      for (const f of data?.fragments ?? []) if (f.anchors !== undefined) cornerIds(f.anchors, sheet.id, edited.id, axis, corners);
      if (sheet === edited) {
        // (the corners of the sheet's drawing objects: an object is as much a range of cells as a sparkline)
        for (const o of edited.config.objects ?? []) for (const c of [o.anchor.from, o.anchor.to]) if (c !== undefined) corners.add(rows ? c.rowId : c.colId);
        // (and the corners of its conditional format ranges)
        cfCornerIds(edited.config.cfRules ?? [], axis, corners);
        cfCornerIds(edited.config.dvRules ?? [], axis, corners);
        for (const e of data?.ignoredErrors ?? []) {
          for (const r of e.regions) for (const id of rows ? [r.startRowId, r.endRowId] : [r.startColId, r.endColId]) corners.add(id);
        }
      }
    }
    for (const entry of this.opaque?.partAnchors ?? []) cornerIds(entry.anchors, entry.sheet ?? '', edited.id, axis, corners);
    const existing = edited.config.keptHeirs;
    if (corners.size === 0 && (existing?.size ?? 0) === 0) return;
    const entries = heirsForDelete(existing, corners, axis, edit.start, edit.count, {
      idAt: (i) => (rows ? edited.getRowId(i) : edited.getColId(i)),
      ensure: (i) => (rows ? edited.ensureRowId(i) : edited.ensureColId(i)),
      indexOf: (id) => (rows ? edited.getRowIndex(id) : edited.getColIndex(id)),
      size: rows ? edited.rowCount : edited.colCount,
    });
    if (entries.size === 0) return;
    edited.config.keptHeirs = new Map([...(existing ?? []), ...entries]);
    this.pendingHeirsWrite = { sheet: edited, entries };
  }

  private pendingHeirsWrite: { sheet: SheetImpl; entries: Map<string, LineHeirs> } | undefined;

  /** Apply `edit` to the anchors of every kept fragment and of the kept parts; returns what changed (the sheets whose kept content, and whether the kept graph). */
  private editKeptAnchors(edit: (anchors: readonly OpaqueAnchorData[], own: string) => readonly OpaqueAnchorData[]): KeptChanges {
    const touched: SheetImpl[] = [];
    for (const sheet of this.sheets.values()) {
      const data = (sheet as SheetImpl).config.opaque;
      if (data === undefined) continue;
      let changed = false;
      const fragments = data.fragments.map((f) => {
        const anchors = f.anchors === undefined ? undefined : edit(f.anchors, sheet.id);
        if (anchors === f.anchors) return f;
        changed = true;
        return { ...f, anchors: anchors as OpaqueAnchorData[] };
      });
      if (!changed) continue;
      (sheet as SheetImpl).config.opaque = { ...data, fragments };
      touched.push(sheet as SheetImpl);
    }
    let graphChanged = false;
    if (this.opaque?.partAnchors !== undefined) {
      const partAnchors = this.opaque.partAnchors.map((entry) => {
        const anchors = edit(entry.anchors, entry.sheet ?? '');
        if (anchors === entry.anchors) return entry;
        graphChanged = true;
        return { ...entry, anchors: anchors as OpaqueAnchorData[] };
      });
      if (graphChanged) {
        this.opaque = { ...this.opaque, partAnchors };
        this.keptGeneration++;
      }
    }
    return { touched, graphChanged };
  }

  /** Write the heirs of deleted corners to the room (inside the caller's transaction): one key each. */
  private writeKeptHeirs(sheet: SheetImpl, entries: ReadonlyMap<string, LineHeirs>): void {
    const ySheet = getWorkbookYTypes(this.collabHandle!.ydoc).sheets.get(sheet.id);
    if (ySheet) writeKeptHeirs(getSheetYTypes(ySheet).meta, entries);
  }

  /** Write kept content that changed to the room (inside the caller's transaction). */
  private writeKeptAnchors(changes: KeptChanges): void {
    if (changes.touched.length === 0 && !changes.graphChanged && changes.movedObjects === undefined) return;
    const types = getWorkbookYTypes(this.collabHandle!.ydoc);
    if (changes.movedObjects !== undefined) {
      // (the version is stamped before an object is written again, in the same transaction)
      stampSchemaVersion(this.collabHandle!.ydoc);
      const ySheet = types.sheets.get(changes.movedObjects.sheet.id);
      if (ySheet) writeSheetObjects(getSheetYTypes(ySheet).meta, changes.movedObjects.objects);
    }
    if (changes.graphChanged) types.meta.set('opaque', sanitizeWorkbookOpaque(this.opaque));
    for (const sheet of changes.touched) {
      const ySheet = types.sheets.get(sheet.id);
      if (ySheet) writeSheetOpaque(getSheetYTypes(ySheet).meta, sheet.config.opaque);
    }
  }

  /**
   * React to a structural edit on a sheet. Insert/delete row/col shift what
   * formulas reference (`affectsFormulas`), so every formula must recompute — the
   * stable-AST refs rebase correctly but nothing recomputes the cached values
   * otherwise, leaving stale totals. Cosmetic changes (column width, row height,
   * hide, freeze) pass `affectsFormulas: false` and must NOT recalc — otherwise a
   * resize drag recomputes the whole workbook on every mousemove. Always mirror
   * the structure to collab when attached. All skipped during a remote apply (the
   * remote already carries recomputed values, and mirroring would echo it back).
   */
  private onStructureChange(edited: SheetImpl, affectsFormulas: boolean, edit?: StructuralEdit): void {
    if (this.isApplyingRemoteChange) return;
    const sheetId = edited.id;
    const shifted = edit && edit.count > 0 ? this.shiftCachedOnlyFormulas(edited, edit) : [];
    // (a name's text follows the rows: what it refers to is rendered again, and the names that changed go to the peers with the structure)
    const namesChanged = this.refreshNameTexts();
    if (affectsFormulas) this.recalculateAllFormulas();
    if (this.collabHandle) {
      const ydoc = this.collabHandle.ydoc;
      // (the heirs of the corners a delete took away were worked out before it: they go out first, outside the undo, so a peer that has the delete has them, and an undo keeps them)
      if (this.pendingHeirsWrite) ydoc.transact(() => this.writeKeptHeirs(this.pendingHeirsWrite!.sheet, this.pendingHeirsWrite!.entries), KEPT_HEIRS_ORIGIN);
      ydoc.transact(() => {
        this.mirrorSheetStructure(sheetId);
        for (const { sheetId: id, row, col } of shifted) this.mirrorCellWrite(id, row, col);
        this.mirrorNames(namesChanged);
        // (the rules whose formulas had ids in the lines that were deleted: one key each)
        this.writePendingCf();
      });
    }
    this.pendingHeirsWrite = undefined;
    this.clearPendingRules();
  }

  /** The rules whose formulas an edit of the sheets rewrote, by sheet and id, until they are written to the room (or dropped when the workbook is not shared). */
  private pendingCf: Map<string, Map<string, CfRule>> = new Map();

  /**
   * Rewrite the trees of the conditional format rules of every sheet with `fn` (it gets a tree and the sheet its rule is on, and returns the new tree, or `undefined` for no change): the rule becomes a new
   * object (what an undo restores is the old one), and is noted to be written to the room. A rule is a value, not a cell: nothing recalculates because of it.
   */
  private rewriteCfTrees(fn: (ast: import('./formula-parser/stable-ast').StableFormulaNode, owner: SheetImpl) => import('./formula-parser/stable-ast').StableFormulaNode | undefined): void {
    for (const sheet of this.sheets.values()) {
      const impl = sheet as SheetImpl;
      const rules = impl.config.cfRules;
      if (rules !== undefined) {
        let changed = false;
        const next = rules.map((rule) => {
          const rewritten = mapCfTrees(rule, (ast) => fn(ast, impl));
          if (rewritten === rule) return rule;
          changed = true;
          this.notePendingCf(impl, rewritten);
          return rewritten;
        });
        if (changed) impl.config.cfRules = next;
      }
      const validations = impl.config.dvRules;
      if (validations !== undefined) {
        let changed = false;
        const next = validations.map((rule) => {
          const rewritten = mapDvTrees(rule, (ast) => fn(ast, impl));
          if (rewritten === rule) return rule;
          changed = true;
          this.notePendingDv(impl, rewritten);
          return rewritten;
        });
        if (changed) impl.config.dvRules = next;
      }
    }
  }

  /** The data validation rules whose formulas an edit of the sheets rewrote, by sheet and id (as `pendingCf`). */
  private pendingDv: Map<string, Map<string, DvRule>> = new Map();

  private notePendingDv(sheet: SheetImpl, rule: DvRule): void {
    let pending = this.pendingDv.get(sheet.id);
    if (pending === undefined) this.pendingDv.set(sheet.id, (pending = new Map()));
    pending.set(rule.id, rule);
  }

  private clearPendingRules(): void {
    this.pendingCf.clear();
    this.pendingDv.clear();
  }

  private notePendingCf(sheet: SheetImpl, rule: CfRule): void {
    let pending = this.pendingCf.get(sheet.id);
    if (pending === undefined) this.pendingCf.set(sheet.id, (pending = new Map()));
    pending.set(rule.id, rule);
  }

  /** Write the rules the pending edits changed (inside the caller's transaction): the schema version first, then one key for each rule. */
  private writePendingCf(): void {
    if (this.pendingCf.size === 0 && this.pendingDv.size === 0) return;
    const ydoc = (this.collabHandle as CollabHandle).ydoc;
    const ySheets = getWorkbookYTypes(ydoc).sheets;
    stampSchemaVersion(ydoc);
    for (const [sheetId, rules] of this.pendingCf) {
      const ySheet = ySheets.get(sheetId);
      if (ySheet) writeSheetCf(getSheetYTypes(ySheet).meta, rules.values());
    }
    for (const [sheetId, rules] of this.pendingDv) {
      const ySheet = ySheets.get(sheetId);
      if (ySheet) writeSheetDv(getSheetYTypes(ySheet).meta, rules.values());
    }
  }

  /** Write the rules that a rename or a delete of a sheet rewrote to the room (one transaction), or forget them when the workbook is not shared. */
  private flushPendingCf(): void {
    if (this.collabHandle && !this.isApplyingRemoteChange && (this.pendingCf.size > 0 || this.pendingDv.size > 0)) this.collabHandle.ydoc.transact(() => this.writePendingCf());
    this.clearPendingRules();
  }

  /**
   * Before a delete drops rows/columns: every formula's range corners inside them move onto the nearest surviving ones
   * (`retargetRangesForDelete`), and the dependency graph follows (its range keys are those corners). Remote structure sync never
   * deletes through the sheet (it reloads the data), so no remote guard is needed. A sheet whose cell store never held a formula is
   * skipped (`CellMap.maybeFormulas`, cleared only by this scan when it saw none).
   */
  private retargetRangeCorners(edited: SheetImpl, edit: StructuralEdit): void {
    if (edit.count <= 0) return;
    // a defined name's references are retargeted the same way (the name's own AST: `refreshNameTexts` renders it after the delete)
    for (const entry of Array.from(this.names.values())) {
      const ast = entry.ast && retargetRangesForDelete(entry.ast, edited, edit);
      if (ast) this.names.set({ ...entry, ast });
    }
    // the formulas of the conditional format rules are not cells: their trees follow the same way
    // (the ranges inside a tree shrink as a cell's do; a relative reference to a single cell of a deleted line moves to the line that takes its place)
    this.rewriteCfTrees((ast) => {
      const ranges = retargetRangesForDelete(ast, edited, edit);
      return retargetAstCellsForDelete(ranges ?? ast, edited, edit) ?? ranges;
    });
    for (const [sheetId, sheet] of this.sheets) {
      const { cells } = sheet as SheetImpl;
      if (!cells.maybeFormulas) continue;
      let anyFormula = false;
      for (const [row, col, cell] of (sheet as SheetImpl).entries()) {
        if (cell.formula !== undefined || cell.formulaAst !== undefined) anyFormula = true;
        if (!cell.formulaAst || cell.cachedOnly) continue;
        const formulaAst = retargetRangesForDelete(cell.formulaAst, edited, edit);
        if (!formulaAst) continue;
        (sheet as SheetImpl).setCell(row, col, { formulaAst });
        const { deps, volatile } = this.formulaDependencies(formulaAst, sheetId);
        this.formulaGraph.addFormula(this.graphKey(sheetId, row, col), cell.formula ?? '', deps, volatile);
      }
      cells.maybeFormulas = anyFormula;
    }
  }

  /**
   * A cached-only formula keeps no stable references, so an insert/delete of rows or columns rewrites the references in its text
   * instead (see `shiftFormulaRefs`: the outcome of a normal formula's stable-id path). The cell's value is the file's cached one and
   * stays. Runs on every sheet, since a formula may point at the edited one, except one that never held a cached-only cell
   * (`CellMap.maybeCachedOnly`, cleared only by this scan when it saw none). Returns the cells whose text changed.
   */
  private shiftCachedOnlyFormulas(edited: SheetImpl, edit: StructuralEdit): Array<{ sheetId: string; row: number; col: number }> {
    const isEditedSheet = (name: string): boolean => this.getSheetIdByName(name) === edited.id;
    const changed: Array<{ sheetId: string; row: number; col: number }> = [];
    for (const [sheetId, sheet] of this.sheets) {
      const { cells } = sheet as SheetImpl;
      if (!cells.maybeCachedOnly) continue;
      let anyCachedOnly = false;
      for (const [row, col, cell] of (sheet as SheetImpl).entries()) {
        if (!cell.cachedOnly) continue;
        anyCachedOnly = true;
        if (!cell.formula) continue;
        const formula = shiftFormulaRefs(cell.formula, edit, sheet === edited, isEditedSheet);
        if (formula === cell.formula) continue;
        (sheet as SheetImpl).setCell(row, col, { formula });
        changed.push({ sheetId, row, col });
      }
      cells.maybeCachedOnly = anyCachedOnly;
    }
    return changed;
  }

  /**
   * @internal Used by the collab binding to apply a remote-driven
   * WorkbookData reload without tripping any guard rails that would
   * otherwise reject setData while collab is attached. Behaves like
   * setData but signals collab origin so consumers can disambiguate.
   */
  _reloadFromCollab(data: import('./types').WorkbookData): void {
    // Suspend history recording AND collab mirroring during the reload —
    // remote edits should not collide with local undo/redo stacks, and
    // mirror calls would echo every remote write back over the wire.
    const wasUndoing = this.isUndoing;
    this.isUndoing = true;
    this.isApplyingRemoteChange = true;
    try {
      this.setData(data, { keepOpaqueParts: true });
    } finally {
      this.isUndoing = wasUndoing;
      this.isApplyingRemoteChange = false;
    }
  }

  // ============================================
  // Collab mirroring helpers (write local mutations into the Y.Doc)
  // ============================================

  /**
   * Echo a cell write at (row, col) into the workbook's Y.Doc so peers
   * receive the change. No-op when collab is detached or we're currently
   * applying a remote update.
   *
   * Mirrors the cell value + the rowId/colId positions, so a brand-new
   * row or column (not present at hydration time) lands on the peer side
   * with its display index intact.
   */
  private mirrorCellWrite(sheetId: string, row: number, col: number): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const sheet = this.sheets.get(sheetId) as SheetImpl | undefined;
    if (!sheet) return;
    const cell = sheet.getCell(row, col);
    if (!cell) return;

    const rowId = sheet.ensureRowId(row);
    const colId = sheet.ensureColId(col);
    const stableKey = getStableCellKey(rowId, colId);

    const ydoc = this.collabHandle.ydoc;
    const yTypes = getWorkbookYTypes(ydoc);
    const ySheetMap = yTypes.sheets.get(sheetId);
    if (!ySheetMap) return;
    const t = getSheetYTypes(ySheetMap);
    if (!t.cells || !t.rowOrder || !t.colOrder) return;

    ydoc.transact(() => {
      // Ensure rowOrder/colOrder entries exist for these IDs at the right index.
      if (t.rowOrder.get(rowId) !== row) t.rowOrder.set(rowId, row);
      if (t.colOrder.get(colId) !== col) t.colOrder.set(colId, col);

      // an internal link or a link with a tooltip is an object in the cell: a client that does not know it must not join (schema 6)
      if (typeof cell.hyperlink === 'object') stampSchemaVersion(ydoc);
      t.cells.set(stableKey, { ...cell });
      if (cell.formulaAst) this.mirrorReferencedIds(sheetId, cell.formulaAst);

      // Pool sync — if the cell references a style/format we haven't
      // mirrored yet, push it now so peers don't render with stale ids.
      if (cell.styleId) {
        const style = this.stylePool.get(cell.styleId);
        if (style && !yTypes.stylePool.has(cell.styleId)) {
          yTypes.stylePool.set(cell.styleId, { ...style });
        }
      }
      if (cell.formatId) {
        const format = this.formatPool.get(cell.formatId);
        if (format && !yTypes.formatPool.has(cell.formatId)) {
          yTypes.formatPool.set(cell.formatId, { ...format });
        }
      }
    });
  }

  /**
   * A reference to a cell nobody has written gives its row and column ids when the formula is entered (on the formula's sheet or on
   * another one). Peers find a reference's cell by those ids in the order maps, so the ids go to the Y.Doc with the formula: without
   * them a peer shows `=#REF!` and computes #REF! for `=B9`, `=Sheet2!B9` or a sheet that was added after the formula (a peer's copy
   * of that text was lost for everyone). Ids a sheet does not know (the deleted-reference and whole-column markers, a 3D span) are skipped.
   */
  private mirrorReferencedIds(formulaSheetId: string, ast: StableFormulaNode): void {
    const ydoc = (this.collabHandle as CollabHandle).ydoc;
    const ySheets = getWorkbookYTypes(ydoc).sheets;
    const mirror = (ref: StableCellRef): void => {
      const targetId = ref.sheetName === undefined ? formulaSheetId : this.getSheetIdByName(ref.sheetName);
      const target = targetId === undefined ? undefined : (this.sheets.get(targetId) as SheetImpl | undefined);
      const yTarget = targetId === undefined ? undefined : ySheets.get(targetId);
      if (!target || !yTarget) return;
      const t = getSheetYTypes(yTarget);
      const row = target.getRowIndex(ref.rowId);
      if (row !== undefined && t.rowOrder.get(ref.rowId) !== row) t.rowOrder.set(ref.rowId, row);
      const col = target.getColIndex(ref.colId);
      if (col !== undefined && t.colOrder.get(ref.colId) !== col) t.colOrder.set(ref.colId, col);
    };
    walkStableAst(ast, (node) => {
      if (node.cellRef) mirror(node.cellRef);
      if (node.rangeRef) {
        mirror(node.rangeRef.start);
        mirror(node.rangeRef.end);
      }
    });
  }

  /** Echo a new sheet into the Y.Doc. */
  private mirrorSheetAdd(sheetId: string, name: string, sheet: SheetImpl): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const ydoc = this.collabHandle.ydoc;
    const yTypes = getWorkbookYTypes(ydoc);
    ydoc.transact(() => {
      const ySheetMap = ensureSheetYMap(yTypes.sheets, sheetId);
      // Seed minimal meta + counts (now safe; sheetMap is integrated).
      const meta = ySheetMap.get('meta') as Y.Map<unknown>;
      meta.set('id', sheetId);
      meta.set('name', name);
      meta.set('rowCount', sheet.rowCount);
      meta.set('colCount', sheet.colCount);
      // Append to sheetIds order if not already present
      const ids = yTypes.sheetIds.toArray();
      if (!ids.includes(sheetId)) {
        yTypes.sheetIds.push([sheetId]);
      }
    });
  }

  /**
   * Echo a sheet deletion. activeSheetId is NOT touched — it's per-user
   * view state; a peer that was viewing the deleted sheet snaps to the
   * first sheet via the defensive fallback in setData.
   */
  private mirrorSheetDelete(sheetId: string): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const ydoc = this.collabHandle.ydoc;
    const yTypes = getWorkbookYTypes(ydoc);
    ydoc.transact(() => {
      yTypes.sheets.delete(sheetId);
      // The names local to the sheet
      const namePrefix = `s:${sheetId}:`;
      for (const key of Array.from(yTypes.names.keys())) {
        if (key.startsWith(namePrefix)) yTypes.names.delete(key);
      }
      // Remove from sheetIds order
      const ids = yTypes.sheetIds.toArray();
      const idx = ids.indexOf(sheetId);
      if (idx !== -1) yTypes.sheetIds.delete(idx, 1);
      // Purge the sheet's comment threads.
      const prefix = `${sheetId}/`;
      for (const key of Array.from(yTypes.threads.keys())) {
        if (key.startsWith(prefix)) yTypes.threads.delete(key);
      }
    });
  }

  /**
   * Echo names into the workbook's `names` map (flat keys, see `nameKey`): the given entries are written when they differ from what the map
   * holds, the given keys removed. Schema 5 is stamped first, in the same transaction, so a client that does not know names is refused
   * before it can read the room.
   */
  private mirrorNames(changed: readonly NameEntry[], removed: readonly string[] = []): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    if (changed.length === 0 && removed.length === 0) return;
    const ydoc = this.collabHandle.ydoc;
    const yNames = getWorkbookYTypes(ydoc).names;
    ydoc.transact(() => {
      if (changed.length > 0) stampSchemaVersion(ydoc);
      for (const entry of changed) {
        const data = this.dataOf(entry);
        const key = nameKey(data.name, data.scope);
        if (JSON.stringify(yNames.get(key)) !== JSON.stringify(data)) yNames.set(key, data);
      }
      for (const key of removed) if (yNames.has(key)) yNames.delete(key);
      // (a sheet's names another peer added while it was deleted)
      dropOrphanNameKeys(ydoc, new Set(this.sheets.keys()));
    });
  }

  /** Echo the date system and the calculation settings into the workbook's `meta` map (flat keys; stamps schema 4 first). */
  private mirrorWorkbookProperties(): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const ydoc = this.collabHandle.ydoc;
    const meta = getWorkbookYTypes(ydoc).meta;
    ydoc.transact(() => {
      if (this.date1904 || this.calcSettings) stampSchemaVersion(ydoc);
      writeWorkbookProperties(meta, { date1904: this.date1904, calcSettings: this.calcSettings });
    });
  }

  /** Echo a sheet rename. */
  private mirrorSheetRename(sheetId: string, newName: string, namesChanged: readonly NameEntry[]): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const ydoc = this.collabHandle.ydoc;
    const yTypes = getWorkbookYTypes(ydoc);
    const ySheetMap = yTypes.sheets.get(sheetId);
    if (!ySheetMap) return;
    const meta = ySheetMap.get('meta') as Y.Map<unknown> | undefined;
    if (!meta) return;
    ydoc.transact(() => {
      meta.set('name', newName);
      this.mirrorNames(namesChanged);
    });
  }


  /**
   * Re-sync a sheet's full structure to the Y.Doc: order maps, dimension
   * maps (heights/widths), hidden sets, filters, sort order, frozen counts,
   * row/col counts. Cells are NOT touched here — they flow via
   * mirrorCellWrite per setCell. Called by the SheetImpl structure-change
   * listener after any structural mutation.
   */
  private mirrorSheetStructure(sheetId: string): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const sheet = this.sheets.get(sheetId) as SheetImpl | undefined;
    if (!sheet) return;
    const ydoc = this.collabHandle.ydoc;
    const yTypes = getWorkbookYTypes(ydoc);
    const ySheetMap = yTypes.sheets.get(sheetId);
    if (!ySheetMap) return;
    const t = getSheetYTypes(ySheetMap);

    const orderSnapshot = sheet.snapshotOrderMaps();

    ydoc.transact(() => {
      // rowOrder: Y.Map<rowId, idx>. Rebuild wholesale (clear + repopulate).
      for (const k of Array.from(t.rowOrder.keys())) t.rowOrder.delete(k);
      for (const [idx, id] of orderSnapshot.rowOrder) t.rowOrder.set(id, idx);

      for (const k of Array.from(t.colOrder.keys())) t.colOrder.delete(k);
      for (const [idx, id] of orderSnapshot.colOrder) t.colOrder.set(id, idx);

      // Drop cells whose row/col id was deleted from the order maps.
      const validRowIds = new Set(orderSnapshot.rowOrder.values());
      const validColIds = new Set(orderSnapshot.colOrder.values());
      const orphans: string[] = [];
      for (const key of t.cells.keys()) {
        const sep = key.indexOf(':');
        const rowId = key.slice(0, sep);
        const colId = key.slice(sep + 1);
        if (!validRowIds.has(rowId) || !validColIds.has(colId)) orphans.push(key);
      }
      for (const k of orphans) t.cells.delete(k);

      // Dimension maps + hidden sets + filters: rebuild from sheet config.
      syncMapToY(t.rowHeights, sheet.config.rowHeights);
      syncMapToY(t.colWidths, sheet.config.colWidths);
      // default formats of columns and rows: flat keys of the sheet's meta map (see y-schema). The styles and formats they name
      // must be in the shared pools too (a cell write does the same for its own).
      const hasLineFormats = Boolean(sheet.config.colStyles?.size || sheet.config.rowStyles?.size);
      if (hasLineFormats) stampSchemaVersion(ydoc);
      syncLineFormats(t.meta, 'col', sheet.config.colStyles);
      syncLineFormats(t.meta, 'row', sheet.config.rowStyles);
      for (const format of [...(sheet.config.colStyles?.values() ?? []), ...(sheet.config.rowStyles?.values() ?? [])]) {
        const style = format.styleId ? this.stylePool.get(format.styleId) : undefined;
        if (format.styleId && style && !yTypes.stylePool.has(format.styleId)) yTypes.stylePool.set(format.styleId, { ...style });
        const numberFormat = format.formatId ? this.formatPool.get(format.formatId) : undefined;
        if (format.formatId && numberFormat && !yTypes.formatPool.has(format.formatId)) yTypes.formatPool.set(format.formatId, { ...numberFormat });
      }
      syncSetToYMap(t.hiddenRows, sheet.config.hiddenRows);
      syncSetToYMap(t.hiddenCols, sheet.config.hiddenCols);
      // the filters as JSON (a multi-select's values are an array in the shared document); the range of the filter and of the sort are flat keys of the meta map (schema 6)
      const filterJson = new Map<string, unknown>();
      for (const [colId, filter] of sheet.config.filters ?? []) filterJson.set(colId, filterToJson(filter));
      if (hasFilterConstructs(sheet.config)) stampSchemaVersion(ydoc);
      syncMapToY(t.filters as Y.Map<unknown>, filterJson);
      setOrDelete(t.meta, 'autoFilter', sheet.config.autoFilter ? { ...sheet.config.autoFilter } : undefined);
      setOrDelete(t.meta, 'sortRegion', sheet.config.sortRegion ? { ...sheet.config.sortRegion } : undefined);
      setOrDelete(t.meta, 'sortExtra', sanitizeSortExtra(sheet.config.sortExtra));

      // Meta updates.
      t.meta.set('rowCount', sheet.rowCount);
      t.meta.set('colCount', sheet.colCount);
      setOrDelete(t.meta, 'frozenRows', sheet.config.frozenRows);
      setOrDelete(t.meta, 'frozenCols', sheet.config.frozenCols);
      setOrDelete(t.meta, 'showGridLines', sheet.config.showGridLines);
      // visibility, tab colour, zoom and right-to-left: flat keys of the meta map (schema 4: the version is stamped before the first of them is written)
      if (hasSheetProperties(sheet.config)) stampSchemaVersion(ydoc);
      writeSheetProperties(t.meta, sheet.config);
      setOrDelete(t.meta, 'sortOrder', sheet.config.sortOrder);
      // how many times rows or columns were inserted or deleted on a sheet that keeps content (S15): what the export and the indicator tell about content that
      // stayed where the file had it comes from it. Written only when there is one (the schema version is stamped before the first write)
      if (sheet.config.opaque?.edits !== undefined) stampSchemaVersion(ydoc);
      setOrDelete(t.meta, OPAQUE_EDITS_KEY, sheet.config.opaque?.edits);
      // Merged regions: keyed by composite stable-ID key so concurrent
      // merges of different ranges by different peers both survive.
      const mergedByKey = new Map<string, MergedRegion>();
      if (sheet.config.mergedRegions) {
        for (const r of sheet.config.mergedRegions) {
          mergedByKey.set(mergedRegionKey(r), r);
        }
      }
      syncMapToY(t.mergedRegions, mergedByKey);
    });
  }

  // ============================================
  // Comment threads
  // ============================================

  /**
   * Wire a sheet's comment store so every mutation emits a `commentChange`
   * event for the UI and mirrors the threads into the Y.Doc.
   */
  private wireCommentListener(sheet: SheetImpl): void {
    sheet.comments.__setChangeListener((event) => this.onCommentChange(sheet.id, event));
  }

  /**
   * Comment-mutation handler: mirror to collab (if attached), trigger a UI
   * re-render (`commentChange`), and surface a semantic `commentEvent` the
   * host app can hook for notifications.
   */
  private onCommentChange(sheetId: string, event: CommentMutationEvent): void {
    this.mirrorThreads(sheetId, [event.threadId]);
    this.events.emit('commentChange', { sheetId });
    this.events.emit('commentEvent', { ...event, sheetId });
  }

  /**
   * Write the given threads of a sheet into the Y.Doc (or remove them there when the store no longer has them). Threads live in a flat
   * top-level `threads` map keyed "sheetId/threadId"; only the threads that changed are written, so an action costs its own thread
   * (not every thread of the sheet) and does not overwrite what a peer did to another thread meanwhile. No-op when collab is detached or
   * a remote update is being applied.
   */
  private mirrorThreads(sheetId: string, threadIds: readonly string[]): void {
    if (!this.collabHandle || this.isApplyingRemoteChange) return;
    const sheet = this.sheets.get(sheetId) as SheetImpl | undefined;
    if (!sheet) return;
    const ydoc = this.collabHandle.ydoc;
    const yTypes = getWorkbookYTypes(ydoc);
    const ySheetMap = yTypes.sheets.get(sheetId);
    // a sheet the room does not hold (a file opened into the shared workbook) has no thread there: a key would be one nobody reads
    if (!ySheetMap) return;
    ydoc.transact(() => {
      const sheetT = getSheetYTypes(ySheetMap);
      for (const id of threadIds) {
        const thread = sheet.comments.snapshotThread(id);
        if (!thread) {
          yTypes.threads.delete(threadKey(sheetId, id));
          continue;
        }
        yTypes.threads.set(threadKey(sheetId, id), thread);
        // Ensure the anchored cell's row/col positions reach peers, so the
        // anchor still resolves when the commented cell is otherwise empty.
        const r = sheet.getRowIndex(thread.anchor.rowId);
        const c = sheet.getColIndex(thread.anchor.colId);
        if (r !== undefined) sheetT.rowOrder.set(thread.anchor.rowId, r);
        if (c !== undefined) sheetT.colOrder.set(thread.anchor.colId, c);
      }
      // (the threads another peer wrote to a sheet that was deleted at the same time)
      dropOrphanThreadKeys(ydoc);
    });
  }
}

/** Whether a sheet holds what only a schema 6 client reads: a filter range, a sort range, or a filter whose criteria are not a plain value. */
function hasFilterConstructs(config: Pick<SheetConfig, 'filters' | 'autoFilter' | 'sortRegion'>): boolean {
  if (config.autoFilter || config.sortRegion) return true;
  for (const filter of config.filters?.values() ?? []) if (filter.criteria.type === 'custom' || filter.criteria.type === 'extra') return true;
  return false;
}

function syncMapToY<V>(yMap: Y.Map<V>, sheetMap: Map<string, V> | undefined): void {
  for (const k of Array.from(yMap.keys())) yMap.delete(k);
  if (!sheetMap) return;
  for (const [k, v] of sheetMap) yMap.set(k, v);
}

function syncSetToYMap(yMap: Y.Map<true>, sheetSet: Set<string> | undefined): void {
  for (const k of Array.from(yMap.keys())) yMap.delete(k);
  if (!sheetSet) return;
  for (const k of sheetSet) yMap.set(k, true);
}

function setOrDelete(yMap: Y.Map<unknown>, key: string, value: unknown): void {
  if (value === undefined) yMap.delete(key);
  else yMap.set(key, value);
}

