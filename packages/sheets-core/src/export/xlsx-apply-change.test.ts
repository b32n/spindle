import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetCell } from '@b32nio/spindle-shared/export/xlsx';
import { importFromXlsx } from './xlsx';
import { fcell, ncell, xlsxWith } from './test-xlsx';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';

// `applyChange`: the swap of the workbook and all that follows it are one call to the host's function (the editor hands it React's `startTransition`, so the render that follows is sliced).

async function book(): Promise<Uint8Array> {
  const rows: Record<number, ReturnType<typeof ncell>[]> = {};
  for (let r = 1; r <= 30; r++) rows[r] = [ncell(`A${r}`, r), fcell(`B${r}`, `A${r}*2`, r * 2)];
  return xlsxWith(rows);
}

/** A file with a merge, a filter, a conditional format, a data validation and a note: each is made after the swap, so each has to be in the run. */
async function richBook(): Promise<Uint8Array> {
  const cells = new Map<string, SpreadsheetCell>();
  for (let r = 0; r < 6; r++) cells.set(`${r}:0`, { value: r === 0 ? 'H' : r % 2 ? 'a' : 'b' });
  const range = (startRow: number, startCol: number, endRow: number, endCol: number) => ({ startRow, startCol, endRow, endCol });
  return exportXlsx({
    sheets: [
      {
        name: 'Rich',
        cells,
        mergedRanges: [range(0, 2, 1, 3)],
        autoFilter: { range: range(0, 0, 5, 0), columns: [{ column: 0, criteria: { kind: 'values', values: ['a'] } }] },
        conditionalFormats: [{ ranges: [range(0, 0, 5, 0)], rules: [{ kind: 'expression', formula: 'A1="a"', priority: 1, format: { style: { bold: true } } }] }],
        dataValidations: [{ ranges: [range(0, 1, 5, 1)], type: 'list', formula1: '"x,y"' }],
        threads: [{ row: 2, col: 0, kind: 'note', comments: [{ author: 'Ann', text: 'look' }] }],
      },
    ],
  });
}

/** What the steps that follow the swap make, counted on the active sheet: all zero on a workbook that has not been swapped. */
function features(wb: WorkbookImpl): { merges: number; filter: boolean; rules: number; validations: number; notes: number } {
  const sheet = wb.getSheet() as SheetImpl;
  return { merges: sheet.getMergedRegions().length, filter: sheet.getAutoFilter() !== undefined, rules: sheet.getConditionalFormats().length, validations: sheet.getDataValidations().length, notes: sheet.comments.getThreads().length };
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

  it('makes the merges, the filter, the conditional formats, the validations and the notes inside the run, not before it and not after it', async () => {
    const wb = new WorkbookImpl('a', 'A');
    const seen: Array<ReturnType<typeof features>> = [];
    await importFromXlsx(await richBook(), wb, {
      applyChange: (run) => {
        seen.push(features(wb));
        run();
        seen.push(features(wb));
      },
    });
    expect(seen).toEqual([
      { merges: 0, filter: false, rules: 0, validations: 0, notes: 0 },
      { merges: 1, filter: true, rules: 1, validations: 1, notes: 1 },
    ]);
    expect(features(wb)).toEqual(seen[1]);
  });

  it('refuses a second run of the change: it throws and the workbook is adopted once', async () => {
    const wb = new WorkbookImpl('a', 'A');
    const adopt = jest.spyOn(wb, '_adoptStaged');
    let second: unknown;
    await importFromXlsx(await book(), wb, {
      applyChange: (run) => {
        run();
        try {
          run();
        } catch (error) {
          second = error;
        }
      },
    });
    expect(second).toEqual(new Error('applyChange: the change was run more than once.'));
    expect(adopt).toHaveBeenCalledTimes(1);
    expect(wb.getCellValue(undefined, 29, 0)).toBe(30);
  });

  it('refuses a run kept for later: the import fails as the host did not run it, and the late call throws and leaves the workbook as it was', async () => {
    const wb = new WorkbookImpl('a', 'A');
    wb.setCellValue(undefined, 0, 0, 'mine');
    const adopt = jest.spyOn(wb, '_adoptStaged');
    const sheets = [...wb.sheets.keys()];
    let kept: (() => void) | undefined;
    await expect(importFromXlsx(await richBook(), wb, { applyChange: (run) => void (kept = run) })).rejects.toThrow('applyChange did not run the change.');
    expect(() => kept?.()).toThrow('applyChange: the change was run after applyChange returned.');
    expect(adopt).not.toHaveBeenCalled();
    expect([...wb.sheets.keys()]).toEqual(sheets);
    expect(wb.getCellValue(undefined, 0, 0)).toBe('mine');
    expect(features(wb)).toEqual({ merges: 0, filter: false, rules: 0, validations: 0, notes: 0 });
  });

  it('refuses a run kept for later after one that ran: the late call throws and nothing is adopted twice', async () => {
    const wb = new WorkbookImpl('a', 'A');
    const adopt = jest.spyOn(wb, '_adoptStaged');
    let kept: (() => void) | undefined;
    await importFromXlsx(await book(), wb, {
      applyChange: (run) => {
        kept = run;
        run();
      },
    });
    expect(() => kept?.()).toThrow('applyChange: the change was run after applyChange returned.');
    expect(adopt).toHaveBeenCalledTimes(1);
  });

  it('closes the change when the host\'s own function throws', async () => {
    const wb = new WorkbookImpl('a', 'A');
    const boom = new Error('host failed');
    let kept: (() => void) | undefined;
    await expect(
      importFromXlsx(await book(), wb, {
        applyChange: (run) => {
          kept = run;
          throw boom;
        },
      })
    ).rejects.toBe(boom);
    expect(() => kept?.()).toThrow('after applyChange returned');
  });
});
