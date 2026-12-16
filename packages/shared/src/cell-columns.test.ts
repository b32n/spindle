import {
  COLUMN_EMPTY,
  COLUMN_FALSE,
  COLUMN_FORMULA,
  COLUMN_NUMBER,
  COLUMN_TEXT,
  COLUMN_TRUE,
  cellColumns,
  columnBytes,
  columnsToEntries,
  formulaOf,
  textOf,
  valueOf,
  type ColumnChunk,
} from './cell-columns';

// The columns of a chunk of cells: the layout of the buffer and what is read back from it.

/** A chunk of the given cells, written the way the worker writes it. */
function chunk(cells: Array<{ row: number; col: number; kind: number; number?: number; text?: string; formula?: string; style?: number; format?: number }>, styles: ColumnChunk['styles'] = [], formats: ColumnChunk['formats'] = [], links: ColumnChunk['links'] = []): ColumnChunk {
  const buffer = new ArrayBuffer(columnBytes(cells.length));
  const columns = cellColumns(buffer, cells.length);
  let text = '';
  cells.forEach((c, i) => {
    columns.rows[i] = c.row;
    columns.cols[i] = c.col;
    columns.numbers[i] = c.number ?? 0;
    columns.styleIds[i] = c.style ?? 0;
    columns.formatIds[i] = c.format ?? 0;
    text += c.text ?? '';
    columns.ends[2 * i] = text.length;
    text += c.formula ?? '';
    columns.ends[2 * i + 1] = text.length;
    columns.kinds[i] = c.kind | (c.formula === undefined ? 0 : COLUMN_FORMULA);
  });
  return { count: cells.length, columns, text, styles, formats, links };
}

describe('the wire format', () => {
  it('has the kinds and the formula bit the protocol documents (a worker and a page of this version agree on them)', () => {
    expect([COLUMN_NUMBER, COLUMN_TEXT, COLUMN_FALSE, COLUMN_TRUE, COLUMN_EMPTY, COLUMN_FORMULA]).toEqual([0, 1, 2, 3, 4, 8]);
  });
});

describe('cellColumns', () => {
  it('lays the columns end to end in 27 bytes a cell, each view aligned for its type', () => {
    for (const n of [0, 1, 2, 7, 1000]) {
      const buffer = new ArrayBuffer(columnBytes(n));
      expect(columnBytes(n)).toBe(27 * n);
      const c = cellColumns(buffer, n);
      expect([c.numbers.length, c.rows.length, c.ends.length, c.cols.length, c.styleIds.length, c.formatIds.length, c.kinds.length]).toEqual([n, n, 2 * n, n, n, n, n]);
      expect([c.numbers.byteOffset, c.rows.byteOffset, c.ends.byteOffset, c.cols.byteOffset, c.styleIds.byteOffset, c.formatIds.byteOffset, c.kinds.byteOffset]).toEqual([0, 8 * n, 12 * n, 20 * n, 22 * n, 24 * n, 26 * n]);
      expect(c.kinds.byteOffset + c.kinds.byteLength).toBe(buffer.byteLength);
    }
  });

  it('keeps the views apart: a write to one column changes no other', () => {
    const buffer = new ArrayBuffer(columnBytes(3));
    const c = cellColumns(buffer, 3);
    c.numbers.fill(1.5);
    c.rows.fill(-1);
    c.ends.fill(0xffffffff);
    c.cols.fill(0xffff);
    c.styleIds.fill(7);
    c.formatIds.fill(9);
    c.kinds.fill(12);
    expect(Array.from(c.numbers)).toEqual([1.5, 1.5, 1.5]);
    expect(Array.from(c.rows)).toEqual([-1, -1, -1]);
    expect(Array.from(c.ends)).toEqual(Array(6).fill(0xffffffff));
    expect(Array.from(c.styleIds)).toEqual([7, 7, 7]);
    expect(Array.from(c.formatIds)).toEqual([9, 9, 9]);
  });
});

describe('reading a chunk', () => {
  const style = { bold: true };
  const format = { code: '0.0' };
  const sample = chunk(
    [
      { row: 0, col: 0, kind: COLUMN_NUMBER, number: 2.5 },
      { row: 0, col: 1, kind: COLUMN_TEXT, text: 'hi', style: 1, format: 1 },
      { row: 1, col: 0, kind: COLUMN_FALSE },
      { row: 1, col: 1, kind: COLUMN_TRUE },
      { row: 2, col: 0, kind: COLUMN_EMPTY, style: 1 },
      { row: 2, col: 1, kind: COLUMN_NUMBER, number: 4, formula: 'A1+1' },
      { row: 3, col: 0, kind: COLUMN_TEXT, text: 'é😀', formula: 'T("x")' },
    ],
    [style],
    [format],
    [[1, 'https://e.com/'], [6, { location: 'S!A1' }]]
  );

  it('reads a number as the same number: whole ones that fit an int32 as integers, -0, fractions, big and non-finite ones as they are', () => {
    const numbers = [0, -0, 1, -1, 7, 2147483647, 2147483648, -2147483648, -2147483649, 0.5, -0.5, 1e300, Number.MAX_SAFE_INTEGER + 2, NaN, Infinity, -Infinity, Number.MIN_VALUE];
    const read = chunk(numbers.map((number, i) => ({ row: i, col: 0, kind: COLUMN_NUMBER, number })));
    numbers.forEach((number, i) => expect(Object.is(valueOf(read, i), number)).toBe(true));
  });

  it('reads the value of each kind', () => {
    expect([0, 1, 2, 3, 4, 5, 6].map((i) => valueOf(sample, i))).toEqual([2.5, 'hi', false, true, null, 4, 'é😀']);
  });

  it('cuts the texts by the ends: a cell\'s value text, then its formula', () => {
    expect(textOf(sample, 0)).toBe('');
    expect(textOf(sample, 1)).toBe('hi');
    expect(formulaOf(sample, 5)).toBe('A1+1');
    expect(textOf(sample, 6)).toBe('é😀');
    expect(formulaOf(sample, 6)).toBe('T("x")');
  });

  it('makes the pairs: key from the row and column, the value, formula, style, number format and a copy of each link', () => {
    const entries = columnsToEntries(sample);
    expect(entries).toEqual([
      ['0:0', { value: 2.5 }],
      ['0:1', { value: 'hi', style, numberFormat: format, hyperlink: 'https://e.com/' }],
      ['1:0', { value: false }],
      ['1:1', { value: true }],
      ['2:0', { value: null, style }],
      ['2:1', { value: 4, formula: 'A1+1' }],
      ['3:0', { value: 'é😀', formula: 'T("x")', hyperlink: { location: 'S!A1' } }],
    ]);
    // (a link's object is the cell's own copy)
    expect(entries[6][1].hyperlink).not.toBe(sample.links[1][1]);
    expect(entries[1][1].style).toBe(style);
  });

  it('makes no pairs of no cells', () => {
    expect(columnsToEntries(chunk([]))).toEqual([]);
  });
});
