import type { ImportLossItem } from '@b32nio/spindle-shared';
import type { ImportLimits } from '../../common/safe-zip';
import { abbreviate } from './capped';

// ---------------------------------------------------------------------------
// What the import limits cut from a file, as loss items. A warning is a line of text for a log; a host shows the import report
// (`ImportLossReport`) to the user, so everything a budget leaves out is also counted here, by kind, and the reader hands the items on
// (`SpreadsheetImportResult.limitLoss`; `importFromXlsx` appends them to the report it returns). One item per kind of cut, all with the
// id `xlsx.package.sizeLimit` (what the detector uses for a package it cannot scan), each naming what was left out, where, and the
// `limits` option that raises the limit.
// ---------------------------------------------------------------------------

export type CutKind =
  | 'cells'
  | 'scan'
  | 'sheets'
  | 'rows'
  | 'ranges'
  | 'columns'
  | 'extLst'
  | 'formulas'
  | 'parts'
  | 'sharedStrings'
  | 'relationships'
  | 'definedNames'
  | 'sheetNames'
  | 'elements'
  | 'numberFormats'
  | 'comments'
  | 'commentText'
  | 'filterItems'
  | 'cfRules'
  | 'cfRanges'
  | 'cfRaw'
  | 'dvRules'
  | 'dvRanges'
  | 'opaque'
  | 'keptItems'
  | 'objects'
  | 'images';

interface Kind {
  label: string;
  /** What happens to what was cut; the first word is `lost` or `approximated`, as in the detector's items. */
  effect: (limits: ImportLimits, memoryBytes?: number) => string;
}

/**
 * What one cell is taken to cost, in bytes, when the `memoryBudget` option of an import turns a budget of memory into a number of cells (a
 * design constant, not a measurement of any run: the benchmark of the worker, `scripts/xlsx-fidelity/bench-import.mts`, records what the
 * reader peaked at for a given number of cells, and `documentation/import-loss.md` says how the constant was chosen). 512 bytes a cell makes
 * a budget of 600 MiB (the plan's proposal for the worker) 1,228,800 cells.
 */
export const BYTES_PER_CELL = 512;

/** The cells a budget of `bytes` of memory allows (`BYTES_PER_CELL` each, rounded down). */
export const cellsWithin = (bytes: number): number => Math.floor(bytes / BYTES_PER_CELL);

/** The cell limit as an item names it: `maxTotalCells`, or the memory budget that lowered it (the option that raises the limit is then the budget's). */
const cellLimit = (l: ImportLimits, memoryBytes?: number): string =>
  memoryBytes === undefined ? `maxTotalCells (${l.maxTotalCells})` : `the memoryBudget option (${memoryBytes} bytes at ${BYTES_PER_CELL} bytes a cell, ${l.maxTotalCells} cells)`;
const raiseCells = (memoryBytes?: number): string => (memoryBytes === undefined ? RAISE : 'raise the memoryBudget option of the import (or leave it out)');

const RAISE = 'raise it with the `limits` option of the import';

const KINDS: Record<CutKind, Kind> = {
  cells: { label: 'sheet(s) cut at the cell limit', effect: (l, m) => `lost: the cells past ${cellLimit(l, m)} over the workbook were not imported; ${raiseCells(m)}` },
  scan: { label: 'sheet(s) cut at the scan limit', effect: (l) => `lost: the rest of the sheet was not read after maxScannedElements (${l.maxScannedElements}) cell, row and column elements over the workbook; ${RAISE}` },
  sheets: { label: 'worksheet(s) not read', effect: (l) => `lost: the sheets past maxSheets (${l.maxSheets}) were not imported (the workbook's entries are read up to four times that); ${RAISE}` },
  rows: { label: 'row(s) with settings left out', effect: (l) => `approximated: the cells are kept, the height, hidden state and style of the rows past maxRows (${l.maxRows}) are not; ${RAISE}` },
  ranges: { label: 'merged range(s) and hyperlink(s) left out', effect: (l) => `lost: past maxRanges (${l.maxRanges}) over the workbook, 1,048,576 merges or 65,530 hyperlinks on a sheet; ${RAISE}` },
  columns: { label: 'column setting(s) left out', effect: (l) => `approximated: the widths and hidden state of the columns past maxColumns (${l.maxColumns}) over the workbook are not kept (16,384 ranges on a sheet); ${RAISE}` },
  extLst: { label: 'extension list(s) not kept', effect: (l) => `lost: the raw extensions (conditional formats, sparklines) past maxExtensionChars (${l.maxExtensionChars}) over the workbook, or over 8 Mi characters on a sheet, are not kept; ${RAISE}` },
  formulas: { label: 'formula(s) not imported', effect: (l) => `approximated: the value is kept, the formula is not (over 8192 characters, or past maxSheetFormulaChars (${l.maxSheetFormulaChars}) or maxFormulaChars (${l.maxFormulaChars}) of expanded shared formulas); ${RAISE}` },
  parts: { label: 'part(s) over the element limit', effect: (l) => `lost: not read, so the reader's defaults are used (more than maxPartElements (${l.maxPartElements}) elements or entries); ${RAISE}` },
  sharedStrings: { label: 'part(s) of the shared strings not read', effect: (l, m) => `lost: the strings past ${cellLimit(l, m)} and the formatting past maxPartElements (${l.maxPartElements}) runs are not kept; ${raiseCells(m)}` },
  relationships: { label: 'part(s) with relationships not read', effect: (l) => `lost: the relationships past maxRelationships (${l.maxRelationships}) over the workbook were not read, so links and comment parts through them are not found; ${RAISE}` },
  definedNames: { label: 'defined name(s) not kept', effect: (l) => `lost: the names past maxPartElements (${l.maxPartElements}) were not read; ${RAISE}` },
  sheetNames: { label: 'sheet name(s) cut at 255 characters', effect: () => 'approximated: the name is shortened (Excel allows 31 characters)' },
  elements: { label: 'sheet element(s) not read', effect: () => 'lost: a sheet element (properties, dimension, views, format) over 64 KiB was not read, so its defaults are used' },
  comments: { label: 'comment(s) not imported', effect: (l) => `lost: the comments past maxComments (${l.maxComments}) or maxCommentChars (${l.maxCommentChars}) characters of text over the workbook were not imported; ${RAISE}` },
  commentText: { label: 'comment(s) cut at 32,767 characters', effect: () => 'approximated: the text is cut at Excel\'s limit of 32,767 characters' },
  filterItems: { label: 'filter value(s) and sort condition(s) left out', effect: (l) => `lost: the filter values, date groups, comparisons and sort conditions past maxFilterItems (${l.maxFilterItems}) over the workbook were not imported, and a filter that lost one is not applied (the rows the file hid stay hidden); ${RAISE}` },
  cfRules: { label: 'conditional format rule(s) left out', effect: (l) => `lost: the conditional format rules past maxCfRules (${l.maxCfRules}) over the workbook, and the rules of a block whose ranges were all past maxCfRanges, were not imported (a rule counts whether it is modelled or kept as written); ${RAISE}` },
  cfRanges: { label: 'conditional format range(s) left out', effect: (l) => `lost: the ranges of conditional formats past maxCfRanges (${l.maxCfRanges}) over the workbook, or past 1,024 in one block, were not imported, so the rules of that block apply to fewer cells than the file says, and a block that was left with no range loses its rules (a block's ranges count once however many rules it has); ${RAISE}` },
  cfRaw: { label: 'conditional format rule(s) not kept as written', effect: (l) => `lost: the original text of a conditional format rule past maxCfRawChars (${l.maxCfRawChars}) characters over the workbook, or over 16,384 characters for one rule, was not kept: a rule that the editor models is kept without what it does not model (extra attributes, extension lists), a rule that it only keeps as written is left out; ${RAISE}` },
  dvRules: { label: 'data validation rule(s) left out', effect: (l) => `lost: the data validation rules past maxDvRules (${l.maxDvRules}) over the workbook were not imported (a rule counts once); ${RAISE}` },
  dvRanges: { label: 'data validation range(s) left out', effect: (l) => `lost: the ranges of data validations past maxDvRanges (${l.maxDvRanges}) over the workbook, or past 1,024 in one rule, were not imported, so the rules apply to fewer cells than the file says; ${RAISE}` },
  opaque: { label: 'part(s) and element(s) kept as written that are over a limit', effect: (l) => `lost: an element of a sheet or of the workbook, or a part, kept as written was left out whole because it is over a limit (over ${l.maxOpaquePartBytes} bytes for a part, ${l.maxOpaqueTotalBytes} bytes or ${l.maxOpaqueParts} parts for the workbook, 256 parts or 8 levels of relationships for one element, 1 Mi characters for a sheet element, or maxExtensionChars (${l.maxExtensionChars}) for all of them); ${RAISE}` },
  keptItems: { label: 'page break(s) and ignored-error range(s) left out', effect: (l) => `lost: past 4,096 page breaks on an axis, 65,536 ignored-error entries on a sheet, or maxRanges (${l.maxRanges}) over the workbook; ${RAISE}` },
  objects: { label: 'drawing object(s) not modelled', effect: (l) => `kept: the drawing is kept as written, but the objects past maxObjects (${l.maxObjects}) over the workbook are neither drawn nor moved with their cells, so they stay where the file put them; ${RAISE}` },
  images: { label: 'picture(s) shown as a placeholder because of a limit', effect: (l) => `kept: the picture is kept as written and saved back, but it is not drawn (a placeholder shows) because it is over maxImages (${l.maxImages}), maxImageBytes (${l.maxImageBytes}) bytes, maxImageTotalBytes (${l.maxImageTotalBytes}) bytes or maxImagePixels (${l.maxImagePixels}) pixels from its own header, or because all the pictures drawn together would be over maxImageTotalPixels (${l.maxImageTotalPixels}) pixels (a part named by many anchors counts once, an SVG as 1,000,000); ${RAISE}` },
  numberFormats: { label: 'number format code(s) over 255 characters', effect: () => 'approximated: kept as written, but not read as a date or time (Excel allows 255 characters)' },
};

/** Entries named in an item's `where`. */
const MAX_WHERE = 5;

interface Tally {
  count: number;
  where: string[];
}

/** The cuts of one import, by kind. `add` is called wherever a budget leaves something out; `items` makes the report. */
export class LimitLoss {
  private readonly tallies = new Map<CutKind, Tally>();

  /** `memoryBytes`: the memory budget that set `limits.maxTotalCells` (the cell items name it instead of `maxTotalCells`); absent when the limit is the caller's own. */
  constructor(
    private readonly limits: ImportLimits,
    private readonly memoryBytes?: number
  ) {}

  /** Count `n` (default one) cut things of `kind`, in `where` (a sheet or part name, quoted shortened; the first few are listed; none for a cut that has no place). Returns whether this is the first of its kind. */
  add(kind: CutKind, where = '', n = 1): boolean {
    let tally = this.tallies.get(kind);
    const first = tally === undefined;
    if (tally === undefined) {
      tally = { count: 0, where: [] };
      this.tallies.set(kind, tally);
    }
    tally.count += n;
    const place = abbreviate(where);
    if (where !== '' && tally.where.length < MAX_WHERE && !tally.where.includes(place)) tally.where.push(place);
    return first;
  }

  /** Whether anything of `kind` was cut. */
  has(kind: CutKind): boolean {
    return this.tallies.has(kind);
  }

  items(): ImportLossItem[] {
    const items: ImportLossItem[] = [];
    for (const [kind, { label, effect }] of Object.entries(KINDS) as Array<[CutKind, Kind]>) {
      const tally = this.tallies.get(kind);
      if (tally === undefined) continue;
      const text = effect(this.limits, this.memoryBytes);
      items.push({
        id: 'xlsx.package.sizeLimit',
        label,
        count: tally.count,
        ...(tally.where.length > 0 ? { where: tally.where } : {}),
        effect: text,
        ...(text.startsWith('approximated') ? { state: 'approximated' as const } : text.startsWith('kept') ? { state: 'kept' as const } : {}),
      });
    }
    return items;
  }
}
