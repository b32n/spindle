import {
  COLUMN_EMPTY,
  COLUMN_FALSE,
  COLUMN_FORMULA,
  COLUMN_MAX_COL,
  COLUMN_MAX_PLACES,
  COLUMN_MAX_ROW,
  COLUMN_NUMBER,
  COLUMN_TEXT,
  COLUMN_TRUE,
  cellColumns,
  columnBytes,
} from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetCellStyle, SpreadsheetLink, SpreadsheetNumberFormat } from '@b32nio/spindle-shared/export/xlsx';
import type { StringTable } from './intern';
import { MIN_INTERNED_CHARS } from './intern';
import { PROTOCOL_VERSION, type ColumnsMessage } from './protocol';

/** The most digits of a key's row or column (the reader's own keys are far shorter; a number of 15 digits is below 2^53). */
const MAX_DIGITS = 15;

/** Reads `row:col` (plain digits, no leading zero) into `at`; whether `key` is one that the columns hold (a row and a column that fit their types). */
function readPosition(key: string, at: { row: number; col: number }): boolean {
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
  if (i === start || i - start > MAX_DIGITS || (i - start > 1 && key.charCodeAt(start) === 48) || row > COLUMN_MAX_ROW || col > COLUMN_MAX_COL) return false;
  at.row = row;
  at.col = col;
  return true;
}

/** The place + 1 of `item` in `list` (it is added the first time: the cells of a chunk that share a style share its place); 0 when the list is full. */
function placeOf<T extends object>(item: T, list: T[], places: Map<T, number>): number {
  let place = places.get(item);
  if (place === undefined) {
    if (list.length >= COLUMN_MAX_PLACES) return 0;
    list.push(item);
    place = list.length;
    places.set(item, place);
  }
  return place;
}

/**
 * A chunk of cells (the reader's `[key, cell]` pairs, in its order) as a `columns` message and the buffer to move with it; `undefined` when some cell is not one the columns carry, and the chunk then
 * goes as the pairs: a key that is not `row:col` of a row and column that fit, a value that is not a number, text, boolean or empty, an array formula (the page refuses it for a plain sheet, as it does
 * when it is sent as a pair), a text or formula of `MIN_INTERNED_CHARS` characters or more (a long string goes through the table once, not once for each cell that has it), or more than 65,535 different
 * styles or number formats in the chunk. A formula, a link, a style and a number format do not make the chunk fall back: the columns carry them. What the page's builder does not read (a cell's
 * `styleIndex`, `sharedString`, `formulaInfo`) is not carried.
 */
export function encodeColumns(index: number, entries: Array<[string, SpreadsheetCell]>, table: StringTable): { message: ColumnsMessage; buffer: ArrayBuffer } | undefined {
  const count = entries.length;
  const buffer = new ArrayBuffer(columnBytes(count));
  const { numbers, rows, ends, cols, styleIds, formatIds, kinds } = cellColumns(buffer, count);
  const styles: SpreadsheetCellStyle[] = [];
  const formats: SpreadsheetNumberFormat[] = [];
  const styleAt = new Map<SpreadsheetCellStyle, number>();
  const formatAt = new Map<SpreadsheetNumberFormat, number>();
  const links: Array<[number, string | SpreadsheetLink]> = [];
  const pieces: string[] = [];
  const at = { row: 0, col: 0 };
  let end = 0;
  for (let i = 0; i < count; i++) {
    const [key, cell] = entries[i];
    if (!readPosition(key, at) || cell.formulaInfo?.type === 'array') return undefined;
    rows[i] = at.row;
    cols[i] = at.col;
    const value = cell.value;
    if (typeof value === 'number') {
      kinds[i] = COLUMN_NUMBER;
      numbers[i] = value;
    } else if (typeof value === 'string') {
      if (value.length >= MIN_INTERNED_CHARS) return undefined;
      kinds[i] = COLUMN_TEXT;
      pieces.push(value);
      end += value.length;
    } else if (typeof value === 'boolean') kinds[i] = value ? COLUMN_TRUE : COLUMN_FALSE;
    else if (value === null) kinds[i] = COLUMN_EMPTY;
    else return undefined;
    ends[2 * i] = end;
    const formula = cell.formula;
    if (formula !== undefined && formula !== '') {
      if (typeof formula !== 'string' || formula.length >= MIN_INTERNED_CHARS) return undefined;
      kinds[i] |= COLUMN_FORMULA;
      pieces.push(formula);
      end += formula.length;
    }
    ends[2 * i + 1] = end;
    if (cell.style) {
      if (typeof cell.style !== 'object' || (styleIds[i] = placeOf(cell.style, styles, styleAt)) === 0) return undefined;
    }
    if (cell.numberFormat) {
      if (typeof cell.numberFormat !== 'object' || (formatIds[i] = placeOf(cell.numberFormat, formats, formatAt)) === 0) return undefined;
    }
    if (cell.hyperlink !== undefined) links.push([i, cell.hyperlink]);
  }
  // (the styles, number formats and links are small objects: they go through the table, a long string in one is sent once)
  const side = table.encode({ styles, formats, links });
  return { message: { v: PROTOCOL_VERSION, type: 'columns', index, count, buffer, text: pieces.join(''), ...side }, buffer };
}
