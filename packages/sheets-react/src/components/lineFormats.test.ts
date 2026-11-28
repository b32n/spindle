import { InMemoryProvider, __resetInMemoryRooms } from '@b32nio/spindle-shared';
import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import { lineFormatsInRanges } from './lineFormats';

const styles = { get: (id: string) => (id === 's1' ? { bold: true } : undefined) };
const formats = { get: (id: string) => (id === 'f1' ? { type: 'currency' as const } : undefined) };
const ids = ['a', 'x', 'b', 'y', 'z', 'c'];
const idAt = (index: number) => ids[index];
const lines = new Map([['a', { styleId: 's1', formatId: 'f1' }], ['b', { styleId: 's1' }]]);

describe('lineFormatsInRanges', () => {
  it('is nothing for no formats', () => {
    expect(lineFormatsInRanges(undefined, idAt, [[0, 6]], styles, formats)).toBeUndefined();
    expect(lineFormatsInRanges(new Map(), idAt, [[0, 6]], styles, formats)).toBeUndefined();
  });

  it('maps the ids at the indexes of the ranges to the style and the number format they name', () => {
    const out = lineFormatsInRanges(lines, idAt, [[0, 3]], styles, formats);
    expect([...out!]).toEqual([[0, { style: { bold: true }, format: { type: 'currency' } }], [2, { style: { bold: true }, format: undefined }]]);
  });

  it('looks only at the indexes of the ranges (the visible and the frozen ones, overlapping or empty)', () => {
    const lookedAt: number[] = [];
    const out = lineFormatsInRanges(lines, (i) => (lookedAt.push(i), idAt(i)), [[4, 4], [2, 3], [0, 3]], styles, formats);
    expect(lookedAt).toEqual([2, 0, 1, 2]);
    expect([...out!.keys()]).toEqual([2, 0]);
    expect(lineFormatsInRanges(lines, idAt, [[3, 5]], styles, formats)?.size).toBe(0);
  });

  it('gives none for an id the pools do not hold, and leaves out an index with no line', () => {
    const out = lineFormatsInRanges(new Map([['a', { styleId: 'old', formatId: 'old' }], ['b', { formatId: 'f1' }]]), (i) => (i === 5 ? undefined : idAt(i)), [[0, 6]], styles, formats);
    expect([...out!]).toEqual([[0, { style: undefined, format: undefined }], [2, { style: undefined, format: { type: 'currency' } }]]);
  });
});

// The canvas asks for the formats of its visible rows and columns on every draw and keeps nothing between draws, so what it draws follows the
// sheet at once. These steps are the ones that change which line is where (or what it holds): none may leave an earlier answer behind.
describe('lineFormatsInRanges follows the sheet (nothing is kept between draws)', () => {
  afterEach(() => __resetInMemoryRooms());

  const rowsOf = (wb: WorkbookImpl, range: [number, number] = [0, 12]) => {
    const sheet = wb.getSheet(undefined);
    const out = lineFormatsInRanges(sheet.config.rowStyles, (r) => sheet.getRowId(r), [range], wb.getStylePool(), wb.getFormatPool());
    return out === undefined ? undefined : [...out.keys()];
  };
  const colsOf = (wb: WorkbookImpl) => {
    const sheet = wb.getSheet(undefined);
    const out = lineFormatsInRanges(sheet.config.colStyles, (c) => sheet.getColId(c), [[0, 12]], wb.getStylePool(), wb.getFormatPool());
    return out === undefined ? undefined : [...out.keys()];
  };
  const workbook = () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    return wb;
  };

  it('a format that is set, changed or removed', () => {
    const wb = workbook();
    const sheet = wb.getSheet(undefined);
    expect(rowsOf(wb)).toBeUndefined();
    const bold = wb.getStylePool().getOrCreate({ bold: true });
    sheet.setRowFormat(3, { styleId: bold });
    sheet.setColFormat(1, { styleId: bold });
    expect(rowsOf(wb)).toEqual([3]);
    expect(colsOf(wb)).toEqual([1]);
    sheet.setRowFormat(5, { styleId: bold });
    expect(rowsOf(wb)).toEqual([3, 5]);
    expect(rowsOf(wb, [4, 12])).toEqual([5]);
    sheet.setRowFormat(3, undefined);
    expect(rowsOf(wb)).toEqual([5]);
  });

  it('rows and columns that are inserted and deleted', () => {
    const wb = workbook();
    const sheet = wb.getSheet(undefined);
    const bold = wb.getStylePool().getOrCreate({ bold: true });
    sheet.setRowFormat(3, { styleId: bold });
    sheet.setColFormat(3, { styleId: bold });
    sheet.insertRows(0, 2);
    sheet.insertCols(1, 1);
    expect(rowsOf(wb)).toEqual([5]);
    expect(colsOf(wb)).toEqual([4]);
    sheet.deleteRows(5, 1);
    sheet.deleteCols(0, 1);
    expect(rowsOf(wb)).toBeUndefined();
    expect(colsOf(wb)).toEqual([3]);
  });

  it('an undo and a redo', () => {
    const wb = workbook();
    const bold = wb.getStylePool().getOrCreate({ bold: true });
    wb.getSheet(undefined).setRowFormat(2, { styleId: bold });
    wb.setCellValue(undefined, 2, 2, 'z');
    expect(rowsOf(wb)).toEqual([2]);
    expect(wb.undo()).toBe(true);
    expect(rowsOf(wb)).toBeUndefined();
    expect(wb.redo()).toBe(true);
    expect(rowsOf(wb)).toEqual([2]);
  });

  it('a remote update', async () => {
    const a = workbook();
    const b = new WorkbookImpl('b', 'B');
    const identity = (name: string) => ({ userId: name, displayName: name, color: '#123456' });
    const ha = await a.attachCollab(new InMemoryProvider(), identity('A'), { roomId: 'lines' });
    const hb = await b.attachCollab(new InMemoryProvider(), identity('B'), { roomId: 'lines' });
    expect(rowsOf(a)).toBeUndefined();
    const bold = b.getStylePool().getOrCreate({ bold: true });
    b.getSheet(undefined).setRowFormat(4, { styleId: bold });
    b.getSheet(undefined).setColFormat(2, { styleId: bold });
    expect(rowsOf(a)).toEqual([4]);
    expect(colsOf(a)).toEqual([2]);
    b.getSheet(undefined).setRowFormat(4, undefined);
    expect(rowsOf(a)).toBeUndefined();
    ha.detach();
    hb.detach();
  });
});
