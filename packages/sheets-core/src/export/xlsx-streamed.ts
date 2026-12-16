import type { CellBuilder } from '@b32nio/spindle-io/xlsx';
import { COLUMN_FORMULA, formulaOf, valueOf, type ColumnChunk } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetLink } from '@b32nio/spindle-shared/export/xlsx';
import type { Cell } from '../types';
import { sanitizeHyperlink } from '../filters';
import { SheetImpl } from '../sheet';
import { SLICE_CELLS, type Steps } from '../slices';
import { getStableCellKey } from '../utils/cell-key';
import { modelFormula } from './xlsx-formulas';
import type { StyleImport } from './xlsx-style';

// ---------------------------------------------------------------------------
// The cells of one sheet built into the model as the worker's chunks arrive (L10-C), not held as chunks and converted when the sheet is whole. Each cell goes into a sheet's store at once, with the ids of its
// row and column, as `loadSteps` would put it; what the model makes of a cell that depends on more than the cell is done when the sheet is whole (`finish`), in the order of the cells, exactly as the
// conversion of a held sheet does it:
//   - the formats and number formats: their ids are made in the order the cells use them, and a cell that is replaced (a reference that comes again) or cut leaves no format in the pools, so the cell holds the
//     file's format until `finish` and the pools are filled then, in the order of the cells;
//   - the formulas: the text the model keeps depends on the workbook's names, which are known when the package is read, so a formula cell holds the file's text until `finish`.
// The worker has said the sheet is plain (`isPlainSheet`: no merge, filter or array formula), so no patch drops a cell, no cell is read by position, and what a patch does is to replace a cell and to link a cell: both
// are done to the store at once. The order of the cells in the store is the order they came in (a cell replaced keeps its place), and so is the order of the ids of the rows and the columns.
// ---------------------------------------------------------------------------

/** The most digits of a row or a column that are read exactly (a number of 15 digits is below 2^53). */
const MAX_DIGITS = 15;

/** Reads `row:col` (plain digits, no leading zero, at most 15 each) into `out`; whether `key` is one. */
function readKey(key: string, out: { row: number; col: number }): boolean {
  const n = key.length;
  let i = 0;
  let row = 0;
  for (; i < n; i++) {
    const d = key.charCodeAt(i) - 48;
    if (d < 0 || d > 9) break;
    row = row * 10 + d;
  }
  if (i === 0 || i > MAX_DIGITS || i === n || key.charCodeAt(i) !== 58 || (i > 1 && key.charCodeAt(0) === 48)) return false;
  const start = ++i;
  let col = 0;
  for (; i < n; i++) {
    const d = key.charCodeAt(i) - 48;
    if (d < 0 || d > 9) return false;
    col = col * 10 + d;
  }
  if (i === start || i - start > MAX_DIGITS || (i - start > 1 && key.charCodeAt(start) === 48)) return false;
  out.row = row;
  out.col = col;
  return true;
}

/** What `finish` needs of the open: the pools' conversions and the workbook's names. */
export interface FinishContext {
  styles: StyleImport;
  fromFile: (formula: string) => string;
  usable: ReadonlySet<string>;
  multi: ReadonlySet<string>;
  /** Told of a cell converted (the build's progress). */
  meter: { done: number };
}

/** What `finish` found over the formulas of the sheet. */
export interface Finished {
  /** Formulas kept as saved because their `@` would pass the parser's limit. */
  limited: number;
  named: Array<{ row: number; col: number; formula: string; saved: Cell['value'] }>;
  /** Some formula is kept as saved (cached only): the calculation settings look for one. */
  cachedOnly: boolean;
}

export class StreamedSheet implements CellBuilder {
  /** The sheet that holds the cells and the ids of rows and columns while they are built (`SheetImpl.adoptCells` gives them to the sheet of the model). */
  readonly sheet = new SheetImpl('streamed', 'streamed');
  /** The store key of each cell, by its ordinal (a patch names a cell by it). */
  private readonly keys: string[] = [];
  /** The file's style and number format of each cell that has one, by ordinal (filled when the first one comes). */
  private styles: Array<SpreadsheetCell['style']> | undefined;
  private formats: Array<SpreadsheetCell['numberFormat']> | undefined;
  /** The greatest row and column of the cells. */
  maxRow = 0;
  maxCol = 0;
  private readonly at = { row: 0, col: 0 };

  /** How many cells the sheet has. */
  get count(): number {
    return this.keys.length;
  }

  add(entries: Array<[string, SpreadsheetCell]>): string | undefined {
    const { at, keys } = this;
    const store = this.sheet.cells;
    for (const [key, source] of entries) {
      if (!readKey(key, at)) return 'a cell whose key is not row:col';
      if (source.formulaInfo?.type === 'array') return 'an array formula in a sheet said to have none';
      const stable = getStableCellKey(this.sheet.ensureRowId(at.row), this.sheet.ensureColId(at.col));
      const before = store.size;
      store.set(stable, this.cellOf(source));
      if (store.size === before) return 'a cell sent twice';
      if (source.style) (this.styles ??= [])[keys.length] = source.style;
      if (source.numberFormat) (this.formats ??= [])[keys.length] = source.numberFormat;
      keys.push(stable);
      if (at.row > this.maxRow) this.maxRow = at.row;
      if (at.col > this.maxCol) this.maxCol = at.col;
    }
    return undefined;
  }

  /** The cells of a chunk of columns (checked by the assembler: rows and columns within the sheet, places within the lists): the same cells `add` makes of the pairs, built from the columns, with no key to read and no cell to copy. */
  addColumns(chunk: ColumnChunk): string | undefined {
    const { keys, sheet } = this;
    const store = sheet.cells;
    const { rows, cols, kinds, styleIds, formatIds } = chunk.columns;
    for (let i = 0; i < chunk.count; i++) {
      const row = rows[i];
      const col = cols[i];
      const stable = getStableCellKey(sheet.ensureRowId(row), sheet.ensureColId(col));
      const cell: Cell = { value: valueOf(chunk, i) };
      if ((kinds[i] & COLUMN_FORMULA) !== 0) cell.formula = formulaOf(chunk, i);
      const before = store.size;
      store.set(stable, cell);
      if (store.size === before) return 'a cell sent twice';
      if (styleIds[i] !== 0) (this.styles ??= [])[keys.length] = chunk.styles[styleIds[i] - 1];
      if (formatIds[i] !== 0) (this.formats ??= [])[keys.length] = chunk.formats[formatIds[i] - 1];
      keys.push(stable);
      if (row > this.maxRow) this.maxRow = row;
      if (col > this.maxCol) this.maxCol = col;
    }
    // (a link is put on its cell after the cell: the properties of a cell are in the order `cellOf` gives them)
    for (const [at, link] of chunk.links) {
      const clean = sanitizeHyperlink(link);
      if (clean !== undefined) (store.get(keys[keys.length - chunk.count + at]) as Cell).hyperlink = clean;
    }
    return undefined;
  }

  /** The cell as it is held until `finish`: the value, the file's text of a formula, the link. */
  private cellOf(source: SpreadsheetCell): Cell {
    const cell: Cell = { value: source.value };
    if (source.formula) cell.formula = source.formula;
    const link = sanitizeHyperlink(source.hyperlink);
    if (link !== undefined) cell.hyperlink = link;
    return cell;
  }

  replace(ordinal: number, source: SpreadsheetCell): string | undefined {
    if (source.formulaInfo?.type === 'array') return 'an array formula in a sheet said to have none';
    this.sheet.cells.set(this.keys[ordinal], this.cellOf(source));
    // (the file's format of the cell is the new cell's: it has one or it has none)
    if (source.style || this.styles !== undefined) (this.styles ??= [])[ordinal] = source.style || undefined;
    if (source.numberFormat || this.formats !== undefined) (this.formats ??= [])[ordinal] = source.numberFormat || undefined;
    return undefined;
  }

  link(ordinal: number, link: string | SpreadsheetLink): void {
    const cell = this.sheet.cells.get(this.keys[ordinal]) as Cell;
    const clean = sanitizeHyperlink(link);
    if (clean !== undefined) cell.hyperlink = clean;
  }

  /**
   * The sheet is whole: the formulas become what the model keeps and the formats get their ids, in the order of the cells (a slice of `SLICE_CELLS` weight at a time, a formula costing 16 as it does when
   * held cells are converted). The cells are then what a held sheet's conversion and load would have made of them.
   */
  *finish(context: FinishContext): Steps<Finished> {
    const { styles, fromFile, usable, multi, meter } = context;
    const store = this.sheet.cells;
    const out: Finished = { limited: 0, named: [], cachedOnly: false };
    let weight = 0;
    let ordinal = 0;
    for (const [key, held] of store) {
      weight += held.formula !== undefined ? 16 : 1;
      if (weight >= SLICE_CELLS) {
        weight = 0;
        yield;
      }
      meter.done++;
      let cell = held;
      if (held.formula !== undefined) {
        const raw = held.formula;
        const made = modelFormula(raw, false, held.value, fromFile, usable, multi);
        // (the cell is made again, so its properties are in the order a converted cell has them)
        cell = { value: held.value, formula: made.formula };
        if (made.cachedOnly) {
          cell.cachedOnly = true;
          out.cachedOnly = true;
        }
        if (made.limited) out.limited++;
        else if (made.named) {
          const at = this.sheet.stableKeyToIndices(key) as { row: number; col: number };
          out.named.push({ row: at.row, col: at.col, formula: `=${raw}`, saved: held.value });
        }
        if (held.hyperlink !== undefined) cell.hyperlink = held.hyperlink;
        store.set(key, cell);
      }
      const style = this.styles?.[ordinal];
      if (style) {
        const styleId = styles.style(style);
        if (styleId) cell.styleId = styleId;
      }
      const format = this.formats?.[ordinal];
      if (format) {
        const formatId = styles.format(format);
        if (formatId) cell.formatId = formatId;
      }
      ordinal++;
    }
    return out;
  }
}
