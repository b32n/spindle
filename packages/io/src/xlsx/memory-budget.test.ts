import { importXlsx, withMemoryBudget } from './reader';
import { BYTES_PER_CELL, cellsWithin } from './read/limit-loss';
import { BYTES_PER_CELL as exported } from './index';
import { smallBook } from './worker/test-books';

describe('the memory budget of an import', () => {
  it('is turned into cells at BYTES_PER_CELL, rounded down: 600 MiB is 1,228,800 cells', () => {
    expect(BYTES_PER_CELL).toBe(512);
    expect(exported).toBe(512);
    expect(cellsWithin(600 * 1024 * 1024)).toBe(1_228_800);
    expect(cellsWithin(511)).toBe(0);
    expect(cellsWithin(512 * 7 + 100)).toBe(7);
  });

  it('lowers the cell limit and never raises it', () => {
    expect(withMemoryBudget({})).toEqual({ limits: undefined, memoryBytes: undefined });
    expect(withMemoryBudget({ memoryBudget: 512 * 10 })).toEqual({ limits: { maxTotalCells: 10 }, memoryBytes: 512 * 10 });
    expect(withMemoryBudget({ memoryBudget: 512 * 10, limits: { maxSheets: 2, maxTotalCells: 50 } })).toEqual({ limits: { maxSheets: 2, maxTotalCells: 10 }, memoryBytes: 5120 });
    // the caller's own limit is lower: it stays, and the items name it
    const own = { maxTotalCells: 5 };
    expect(withMemoryBudget({ memoryBudget: 512 * 10, limits: own })).toEqual({ limits: own, memoryBytes: undefined });
    // as many cells as the default limit is no cut
    expect(withMemoryBudget({ memoryBudget: 512 * 5_000_000 }).memoryBytes).toBeUndefined();
    // a budget of nothing allows no cell
    expect(withMemoryBudget({ memoryBudget: 0 }).limits).toEqual({ maxTotalCells: 0 });
  });

  it('is no budget when it is not a number from 0 up', () => {
    for (const bad of [NaN, -1, Infinity, -Infinity, '5120' as unknown as number, null as unknown as number, {} as unknown as number]) {
      expect(withMemoryBudget({ memoryBudget: bad })).toEqual({ limits: undefined, memoryBytes: undefined });
    }
  });

  it('keeps the cells it allows and tells what it cut under xlsx.package.sizeLimit, naming the option that raises it', async () => {
    const bytes = await smallBook(2, 10);
    const whole = await importXlsx(bytes);
    expect(whole.limitLoss).toEqual([]);
    const cut = await importXlsx(bytes, { memoryBudget: BYTES_PER_CELL * 40 });
    expect(cut.sheets.reduce((n, s) => n + s.cells.size, 0)).toBe(40);
    const item = cut.limitLoss?.find((i) => i.label === 'sheet(s) cut at the cell limit');
    expect(item).toMatchObject({ id: 'xlsx.package.sizeLimit' });
    expect(item?.effect).toBe(`lost: the cells past the memoryBudget option (${BYTES_PER_CELL * 40} bytes at ${BYTES_PER_CELL} bytes a cell, 40 cells) over the workbook were not imported; raise the memoryBudget option of the import (or leave it out)`);
    // the budget is no cut when the file fits in it
    expect((await importXlsx(bytes, { memoryBudget: BYTES_PER_CELL * 60 })).limitLoss).toEqual([]);
    // a budget of nothing keeps no cell
    expect((await importXlsx(bytes, { memoryBudget: 0 })).sheets.every((s) => s.cells.size === 0)).toBe(true);
  });

  it('says maxTotalCells when that is the limit that cut, with or without a larger budget', async () => {
    const bytes = await smallBook(1, 10);
    const result = await importXlsx(bytes, { limits: { maxTotalCells: 12 }, memoryBudget: BYTES_PER_CELL * 100 });
    const item = result.limitLoss?.find((i) => i.label === 'sheet(s) cut at the cell limit');
    expect(item?.effect).toContain('maxTotalCells (12)');
    expect(item?.effect).toContain('raise it with the `limits` option');
    expect(item?.effect).not.toContain('memoryBudget');
  });
});
