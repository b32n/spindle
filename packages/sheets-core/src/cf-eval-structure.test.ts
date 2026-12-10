import fs from 'node:fs';
import path from 'node:path';
import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import { importFromXlsx } from './export/xlsx';
import { SortManager } from './features/sort';
import type { CfPaint } from './cf-eval';
import type { SheetImpl } from './sheet';
import { WorkbookImpl } from './workbook';

// Insert, delete and sort of rows, end to end through the real chain: a file opened by the real reader into the real workbook, its rules asked about by the real painter. The rules are places on the sheet and follow
// their cells; their formulas follow the cells they name; what a cell shows is worked out from the value that is there now.

const FIXTURES = path.resolve(__dirname, '../../../fixtures/xlsx');

async function openFile(name: string): Promise<{ wb: WorkbookImpl; sheet: SheetImpl }> {
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(new Uint8Array(fs.readFileSync(path.join(FIXTURES, name))), wb);
  return { wb, sheet: wb.getSheet() as SheetImpl };
}

/** The painter's answer for a column of the first sheet, rows `from` to `to`, in one frame. */
function paints(wb: WorkbookImpl, sheet: SheetImpl, col: number, from: number, to: number): Array<CfPaint | undefined> {
  const painter = wb.getCfPainter(sheet.id);
  painter.begin();
  return Array.from({ length: to - from + 1 }, (_, i) => painter.resolve(from + i, col));
}

const value = (sheet: SheetImpl, row: number, col = 0): unknown => sheet.getCell(row, col)?.value;
const RED = { fontColor: '#9c0006', backgroundColor: '#ffc7ce' };

describe('cf-basic.xlsx through the painter', () => {
  it('formats the cells as the rules of the file say: the first rule to set a property wins it, the others combine, stopIfTrue stops the rest', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    // column A holds 6, 9, 1, 4, 7, 10, 2, 5, 8, 0 in rows 2 to 11: "greater than 7" (red), then "even" (bold green, stops)
    expect(Array.from({ length: 10 }, (_, i) => value(sheet, i + 1))).toEqual([6, 9, 1, 4, 7, 10, 2, 5, 8, 0]);
    const a = paints(wb, sheet, 0, 1, 10);
    // 6 is even only: the even rule's whole format
    expect(a[0]?.style).toEqual({ bold: true, fontColor: '#006100', backgroundColor: '#c6efce' });
    // 9 is over 7 and odd: the red format of the higher priority
    expect(a[1]?.style).toMatchObject(RED);
    // 10 is over 7 and even: red from the higher priority, bold from the even rule, and nothing after the rule that stops
    expect(a[5]?.style).toEqual({ ...RED, bold: true });
    // the header and the cells under the ranges have none
    expect(paints(wb, sheet, 0, 0, 0)[0]).toBeUndefined();
    expect(paints(wb, sheet, 0, 11, 12)).toEqual([undefined, undefined]);
  });

  it('draws the colour scale, the data bar and the icon set from the first to the last cell of their columns', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    const scale = paints(wb, sheet, 3, 1, 10).map((p) => p?.fill);
    expect(scale[0]).toBeDefined();
    expect(scale[9]).toBeDefined();
    expect(scale[0]).not.toBe(scale[9]);
    const bars = paints(wb, sheet, 4, 1, 10).map((p) => p?.bar?.length ?? -1);
    expect(bars.every((n) => n >= 0 && n <= 1)).toBe(true);
    expect(bars).toEqual([...bars].sort((x, y) => x - y));
    const icons = paints(wb, sheet, 5, 1, 10).map((p) => p?.icon?.index ?? -1);
    expect(icons[0]).toBe(0);
    expect(icons[9]).toBeGreaterThan(0);
    expect(icons).toEqual([...icons].sort((x, y) => x - y));
  });

  it('text rules, blank and error rules apply to column B (the editor’s reading of each)', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    const b = paints(wb, sheet, 1, 1, 10);
    // apple (rows 2, 5, 8): contains "an"? no; contains "a": yes; "banana" contains "an" (red) and "a"
    expect(b[1]?.style).toMatchObject(RED);
    // the empty text is blank: the rule about blanks formats it; the #N/A cell is an error: the rule about errors does
    expect(b[4]?.style).toMatchObject(RED);
    expect(b[9]?.style).toMatchObject(RED);
  });
});

describe('structural edits move the rules with their cells', () => {
  it('rows inserted above: the cells and their formats are lower, the new rows have none, and the rule’s formula still reads its own row', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    const before = paints(wb, sheet, 0, 1, 10).map((p) => p?.style);
    sheet.insertRows(0, 3);
    expect(paints(wb, sheet, 0, 0, 3)).toEqual([undefined, undefined, undefined, undefined]);
    expect(paints(wb, sheet, 0, 4, 13).map((p) => p?.style)).toEqual(before);
    // a row inserted inside the range: the range grows with the rows, the new row is under the rules
    sheet.insertRows(8, 1);
    expect(value(sheet, 8)).toBeUndefined();
    const inside = paints(wb, sheet, 0, 4, 14).map((p) => p?.style);
    expect(inside.slice(0, 4)).toEqual(before.slice(0, 4));
    expect(inside.slice(5)).toEqual(before.slice(4));
  });

  it('a row deleted: the others keep their formats at their new places, and a delete of every row of the range takes the rules away', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    const before = paints(wb, sheet, 0, 1, 10).map((p) => p?.style);
    sheet.deleteRows(3, 1);
    expect(paints(wb, sheet, 0, 1, 9).map((p) => p?.style)).toEqual([...before.slice(0, 2), ...before.slice(3)]);
    sheet.deleteRows(1, 9);
    expect(paints(wb, sheet, 0, 0, 3)).toEqual([undefined, undefined, undefined, undefined]);
  });

  it('a column inserted before the data moves the rules sideways', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    const before = paints(wb, sheet, 0, 1, 10).map((p) => p?.style);
    sheet.insertCols(0, 1);
    expect(paints(wb, sheet, 0, 1, 10)).toEqual(Array(10).fill(undefined));
    expect(paints(wb, sheet, 1, 1, 10).map((p) => p?.style)).toEqual(before);
  });

  it('a sort moves the cells and the rules stay over the rows that were sorted: each cell is formatted by the value that is there now', async () => {
    const { wb, sheet } = await openFile('cf-basic.xlsx');
    SortManager.sortRows(sheet, [{ column: 0, direction: 'asc' }]);
    const values = Array.from({ length: 10 }, (_, i) => value(sheet, i + 1) as number);
    expect(values).toEqual([0, 1, 2, 4, 5, 6, 7, 8, 9, 10]);
    // (the oracle: a workbook of the same file in which the sorted values were typed in; what a cell shows is a function of the value that is there, the rules over the rows, and the other values of the range)
    const typed = await openFile('cf-basic.xlsx');
    values.forEach((v, i) => typed.wb.setCellValue(undefined, i + 1, 0, v));
    const sorted = paints(wb, sheet, 0, 1, 10);
    expect(sorted).toEqual(paints(typed.wb, typed.sheet, 0, 1, 10));
    expect(sorted.some((p) => p?.style !== undefined)).toBe(true);
    // (every cell of the range is under some rule of the column, so every cell has a format of the rules')
    expect(sorted.every((p) => p?.style?.fontColor !== undefined)).toBe(true);
  });
});

describe('a file made of a few rules and cells', () => {
  it('rules written by the real writer and read by the real reader are the rules the painter works from, in the file’s order of priority', async () => {
    const bytes = await exportXlsx({
      sheets: [
        {
          name: 'S',
          cells: new Map([['0:0', { value: 1 }], ['1:0', { value: 5 }], ['2:0', { value: 9 }]]),
          conditionalFormats: [
            { ranges: [{ startRow: 0, startCol: 0, endRow: 2, endCol: 0 }], rules: [{ kind: 'cellIs', operator: 'greaterThan', formulas: ['4'], priority: 7, format: { style: { bold: true } } }] },
            { ranges: [{ startRow: 0, startCol: 0, endRow: 2, endCol: 0 }], rules: [{ kind: 'cellIs', operator: 'greaterThan', formulas: ['7'], priority: 3, format: { style: { bold: false, italic: true } } }] },
          ],
        },
      ],
    });
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(bytes, wb);
    const sheet = wb.getSheet() as SheetImpl;
    expect(paints(wb, sheet, 0, 0, 2).map((p) => p?.style)).toEqual([undefined, { bold: true }, { bold: false, italic: true }]);
  });
});
