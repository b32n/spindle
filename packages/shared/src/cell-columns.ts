import type { SpreadsheetCell, SpreadsheetCellStyle, SpreadsheetLink, SpreadsheetNumberFormat } from './export/xlsx';

// A chunk of a sheet's cells as columns in one buffer (L10-D2), the form the import worker hands a plain sheet's cells to the page in (`columns` message of the import protocol).
//
// A cell is a row, a column, a value of one of five kinds (a number, a text, false, true, empty), the place of its style and of its number format in two short lists that belong to the chunk
// (0: none), and maybe a formula and a link. The numbers, rows, columns, places and kinds are typed arrays over one `ArrayBuffer` (27 bytes a cell, moved between the threads, not
// cloned); the texts (the text values and the formulas) are one string that the `ends` of the cells cut up. The page builds its cells from the columns, with no `row:col` key string and no object a
// cell is cloned as.
//
//   numbers   Float64   the value of a number cell (0 for the others)
//   rows      Int32     the row (from 0)
//   ends      Uint32    two for each cell: where the text of its value ends and where its formula ends in `text` (a piece starts where the one before ends; no text is an empty piece)
//   cols      Uint16    the column (from 0)
//   styleIds  Uint16    the place + 1 of the cell's style in the chunk's list of styles, 0 for none
//   formatIds Uint16    the same for the number format
//   kinds     Uint8     `COLUMN_*` of the value, plus `COLUMN_FORMULA` when the cell has a formula

/** The kinds of a cell's value (the low three bits of `kinds`). */
export const COLUMN_NUMBER = 0;
export const COLUMN_TEXT = 1;
export const COLUMN_FALSE = 2;
export const COLUMN_TRUE = 3;
export const COLUMN_EMPTY = 4;
/** The cell has a formula (a bit of `kinds`): its text is the second piece of the cell in `text`. */
export const COLUMN_FORMULA = 8;
/** What the bits of a kind can hold. */
export const COLUMN_KIND_MASK = 7;
export const COLUMN_FLAGS_MASK = COLUMN_FORMULA;

/** The largest row and column a chunk holds, and the most places in its lists of styles and number formats: what the column types take. */
export const COLUMN_MAX_ROW = 0x7fffffff;
export const COLUMN_MAX_COL = 0xffff;
export const COLUMN_MAX_PLACES = 0xffff;

/** Bytes of the buffer of a chunk of `count` cells. */
export const columnBytes = (count: number): number => 27 * count;

/** The columns of a chunk (views over its buffer). */
export interface CellColumns {
  numbers: Float64Array;
  rows: Int32Array;
  ends: Uint32Array;
  cols: Uint16Array;
  styleIds: Uint16Array;
  formatIds: Uint16Array;
  kinds: Uint8Array;
}

/** The views of a buffer of `columnBytes(count)` bytes. */
export function cellColumns(buffer: ArrayBuffer, count: number): CellColumns {
  return {
    numbers: new Float64Array(buffer, 0, count),
    rows: new Int32Array(buffer, 8 * count, count),
    ends: new Uint32Array(buffer, 12 * count, 2 * count),
    cols: new Uint16Array(buffer, 20 * count, count),
    styleIds: new Uint16Array(buffer, 22 * count, count),
    formatIds: new Uint16Array(buffer, 24 * count, count),
    kinds: new Uint8Array(buffer, 26 * count, count),
  };
}

/** A chunk of cells as columns, as the page has checked it. */
export interface ColumnChunk {
  count: number;
  columns: CellColumns;
  /** The texts of the chunk (see above). */
  text: string;
  /** The styles and number formats the cells name by place. */
  styles: SpreadsheetCellStyle[];
  formats: SpreadsheetNumberFormat[];
  /** The links of cells of the chunk by place in it, the places rising. */
  links: Array<[at: number, link: string | SpreadsheetLink]>;
}

/** The text value of the cell at `at` (the piece between the end of the one before and its own end). */
export const textOf = (chunk: ColumnChunk, at: number): string => chunk.text.slice(at === 0 ? 0 : chunk.columns.ends[2 * at - 1], chunk.columns.ends[2 * at]);

/** The formula of the cell at `at` (a cell of `COLUMN_FORMULA`). */
export const formulaOf = (chunk: ColumnChunk, at: number): string => chunk.text.slice(chunk.columns.ends[2 * at], chunk.columns.ends[2 * at + 1]);

/** The value of the cell at `at`. */
export function valueOf(chunk: ColumnChunk, at: number): SpreadsheetCell['value'] {
  const kind = chunk.columns.kinds[at] & COLUMN_KIND_MASK;
  if (kind === COLUMN_NUMBER) {
    const number = chunk.columns.numbers[at];
    // (a whole number that fits is given as an integer, so the engine holds it as a small integer in the cell, not as a boxed double: -0 is not one)
    const whole = number | 0;
    return whole === number && (whole !== 0 || 1 / number > 0) ? whole : number;
  }
  if (kind === COLUMN_TEXT) return textOf(chunk, at);
  if (kind === COLUMN_EMPTY) return null;
  return kind === COLUMN_TRUE;
}

/** The cells of a chunk as the reader's pairs would have them (`[key, cell]`, the cell with its value, formula, style, number format and link). */
export function columnsToEntries(chunk: ColumnChunk): Array<[string, SpreadsheetCell]> {
  const out: Array<[string, SpreadsheetCell]> = [];
  const { rows, cols, kinds, styleIds, formatIds } = chunk.columns;
  for (let i = 0; i < chunk.count; i++) {
    const cell: SpreadsheetCell = { value: valueOf(chunk, i) };
    if ((kinds[i] & COLUMN_FORMULA) !== 0) cell.formula = formulaOf(chunk, i);
    if (styleIds[i] !== 0) cell.style = chunk.styles[styleIds[i] - 1];
    if (formatIds[i] !== 0) cell.numberFormat = chunk.formats[formatIds[i] - 1];
    out.push([`${rows[i]}:${cols[i]}`, cell]);
  }
  for (const [at, link] of chunk.links) out[at][1].hyperlink = typeof link === 'string' ? link : { ...link };
  return out;
}
