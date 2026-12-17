import { importFromXlsx } from './xlsx';
import { fcell, ncell, xlsxWith } from './test-xlsx';
import { WorkbookImpl } from '../workbook';

// `applyChange`: the swap of the workbook and all that follows it are one call to the host's function (the editor hands it React's `startTransition`, so the render that follows is sliced).

async function book(): Promise<Uint8Array> {
  const rows: Record<number, ReturnType<typeof ncell>[]> = {};
  for (let r = 1; r <= 30; r++) rows[r] = [ncell(`A${r}`, r), fcell(`B${r}`, `A${r}*2`, r * 2)];
  return xlsxWith(rows);
}

describe('applyChange', () => {
  it('is called once, with the whole change in the run: the workbook is old before it and whole after it, and the events come inside it', async () => {
    const bytes = await book();
    const wb = new WorkbookImpl('a', 'A');
    const seen: string[] = [];
    wb.on('workbookChange', () => seen.push('event'));
    let calls = 0;
    const result = await importFromXlsx(bytes, wb, {
      applyChange: (run) => {
        calls++;
        seen.push(`before:${wb.getCellValue(undefined, 29, 0)}`);
        run();
        seen.push(`after:${wb.getCellValue(undefined, 29, 0)}`);
      },
    });
    expect(calls).toBe(1);
    expect(seen).toEqual(['before:null', 'event', 'after:30']);
    expect(result.warnings).toEqual([]);
    const plain = new WorkbookImpl('b', 'B');
    expect(await importFromXlsx(bytes, plain)).toEqual(result);
    expect([wb.getCellValue(undefined, 29, 1), wb.getCell(undefined, 29, 1)?.formula]).toEqual([plain.getCellValue(undefined, 29, 1), plain.getCell(undefined, 29, 1)?.formula]);
  });

  it('throws what the change throws, even when the host keeps what its callback throws to itself (as React does)', async () => {
    const wb = new WorkbookImpl('a', 'A');
    const boom = new Error('the swap failed');
    jest.spyOn(wb, '_adoptStaged').mockImplementation(() => {
      throw boom;
    });
    await expect(
      importFromXlsx(await book(), wb, {
        applyChange: (run) => {
          try {
            run();
          } catch {
            // swallowed, as `startTransition` reports it elsewhere
          }
        },
      })
    ).rejects.toBe(boom);
  });

  it('refuses a host that does not run the change', async () => {
    const wb = new WorkbookImpl('a', 'A');
    await expect(importFromXlsx(await book(), wb, { applyChange: () => undefined })).rejects.toThrow('applyChange did not run the change.');
  });
});
