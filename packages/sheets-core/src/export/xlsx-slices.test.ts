import { exportToXlsx, importFromXlsx, type ImportFromXlsxOptions } from './xlsx';
import { HOLD_CELLS } from './xlsx-internal';
import { fcell, ncell, xlsxWith } from './test-xlsx';
import { WorkbookImpl } from '../workbook';

// The build of the model in slices (`toSheetData` yields every 1,024 cells): a sheet with more cells than a slice, and a legacy array formula over a range longer than one, gives what a small one does,
// whatever the length of a slice.

const ROWS = 1_300;

describe('a legacy array over a range longer than a slice', () => {
  it('keeps the saved results of every cell, with a slice of any length (0 pauses at every check)', async () => {
    const rows: Record<number, ReturnType<typeof ncell>[]> = {};
    for (let r = 1; r <= ROWS; r++) rows[r] = [ncell(`A${r}`, r), r === 1 ? fcell('C1', `ROW(A1:A${ROWS})`, 1, `t="array" ref="C1:C${ROWS}"`) : ncell(`C${r}`, r)];
    const bytes = await xlsxWith(rows);
    const byDefault = new WorkbookImpl('a', 'A');
    const paused = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, byDefault);
    await importFromXlsx(bytes, paused, { sliceMs: 0 });
    const grid = (wb: WorkbookImpl): unknown[] => Array.from({ length: ROWS * 3 }, (_, i) => wb.getCell(undefined, Math.floor(i / 3), i % 3));
    expect(grid(paused)).toEqual(grid(byDefault));
    for (const wb of [byDefault, paused]) {
      expect(wb.getCellValue(undefined, 0, 2)).toBe(1);
      expect(wb.getCellValue(undefined, ROWS - 1, 2)).toBe(ROWS);
      expect(wb.getCell(undefined, 0, 2)).toMatchObject({ cachedOnly: true, arraySpan: { rows: ROWS, cols: 1 } });
    }
    // and it writes back as it was read
    const again = new WorkbookImpl('c', 'C');
    await importFromXlsx(await exportToXlsx(byDefault), again);
    expect(again.getCellValue(undefined, ROWS - 1, 2)).toBe(ROWS);
  });
});

describe('an import that holds the file\'s cells until the model is made (the internal option the memory benchmark\'s reference uses)', () => {
  it('gives the workbook, the loss and the warnings the default import gives', async () => {
    const rows: Record<number, ReturnType<typeof ncell>[]> = {};
    for (let r = 1; r <= 40; r++) rows[r] = [ncell(`A${r}`, r), fcell(`B${r}`, `A${r}*2`, r * 2)];
    const bytes = await xlsxWith(rows);
    const byDefault = new WorkbookImpl('a', 'A');
    const held = new WorkbookImpl('b', 'B');
    const first = await importFromXlsx(bytes, byDefault);
    const second = await importFromXlsx(bytes, held, { [HOLD_CELLS]: true } as ImportFromXlsxOptions);
    const grid = (wb: WorkbookImpl): unknown[] => Array.from({ length: 80 }, (_, i) => [wb.getCellValue(undefined, Math.floor(i / 2), i % 2), wb.getCell(undefined, Math.floor(i / 2), i % 2)?.formula]);
    expect(grid(held)).toEqual(grid(byDefault));
    expect(second).toEqual(first);
    expect(held.getCellValue(undefined, 39, 1)).toBe(80);
  });
});
