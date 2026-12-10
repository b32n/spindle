import type { SpreadsheetCell, SpreadsheetExportInput } from '@b32nio/spindle-shared/export/xlsx';
import { exportXlsx } from '../writer';

/** A workbook of `sheets` worksheets (`Sheet1`...), `rows` x 3 cells each (a number, a text, a formula with its result), as the bytes of a file; for the worker tests, which need a few sheets and chunks. */
export async function smallBook(sheets: number, rows: number): Promise<Uint8Array> {
  const input: SpreadsheetExportInput = {
    sheets: Array.from({ length: sheets }, (_, s) => {
      const cells = new Map<string, SpreadsheetCell>();
      for (let r = 0; r < rows; r++) {
        cells.set(`${r}:0`, { value: r + s });
        cells.set(`${r}:1`, { value: `text ${r}` });
        cells.set(`${r}:2`, { value: (r + s) * 2, formula: `A${r + 1}*2` });
      }
      return { name: `Sheet${s + 1}`, cells };
    }),
  };
  return exportXlsx(input);
}
