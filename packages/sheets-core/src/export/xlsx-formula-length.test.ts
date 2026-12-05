import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

// Excel's longest formula is 8,192 characters (S14). A longer one is never in a file: the importer keeps its value and not the formula, and says so
// (`xlsx.package.sizeLimit`, "formula(s) not imported"); the editor accepts a formula of up to 10,000 characters, and the exporter writes one over the
// file's limit as its value only and says so to `onWarning`, one line for each of the first ten formulas (the id `xlsx.package.sizeLimit`, the sheet and
// the cell) and one line counting the rest. Who sees that line is the host that sets `onExportWarning` on the editor (or `onWarning` of `exportWorkbookFile`):
// the editor shows nothing of its own, so a host that sets neither loses the formula's text without being told. One limit, told on both ways.

/** `SUM(1,1,...,1)`, exactly `length` characters, which the engine calculates (the engine takes a chain of `+1` only so far, and keeps such a formula as cached-only). */
const sumOfOnes = (length: number): string => {
  const middle = length - 5;
  return `SUM(${middle % 2 === 1 ? '1' : '11'}${',1'.repeat(Math.floor((middle - (middle % 2 === 1 ? 1 : 2)) / 2))})`;
};

const sheetXml = async (bytes: Uint8Array): Promise<string> => (await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
const formulasOf = (xml: string): string[] => [...xml.matchAll(/<f>([^<]*)<\/f>/g)].map((m) => m[1]);

describe('formulas at Excel\'s length limit', () => {
  it('imports a formula of 8,192 characters as a formula and one of 8,193 as its value, reporting the second as a cut limit', async () => {
    const bytes = new Uint8Array(fs.readFileSync(path.resolve(__dirname, '../../../../fixtures/xlsx/formula-too-long.xlsx')));
    const wb = new WorkbookImpl('wb', 'WB');
    const { warnings, loss } = await importFromXlsx(bytes, wb);
    expect(warnings).toEqual(['Limits: formulas left out, their values kept: 1 over 8192 characters (and the cells of a shared formula with such a master).']);
    expect(loss.items.filter((i) => i.id === 'xlsx.package.sizeLimit')).toEqual([
      expect.objectContaining({ label: 'formula(s) not imported', count: 1, state: 'approximated', where: ['Limits'], effect: expect.stringContaining('the value is kept, the formula is not (over 8192 characters') }),
    ]);
    const kept = wb.getCell(undefined, 0, 1);
    expect(kept?.formula).toBe(`=LEN("${'x'.repeat(8185)}")`);
    expect(kept?.value).toBe(8185);
    expect(wb.getCell(undefined, 1, 1)).toEqual({ value: 8186 });
  });

  it('exports a typed formula of 8,192 characters as a formula, and one of 8,193 and one of 9,999 as their value only, with a warning for each that names the id, the sheet and the cell', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    for (const [row, length] of [[0, 8192], [1, 8193], [2, 9999]]) {
      expect(sumOfOnes(length)).toHaveLength(length);
      wb.setFormula(undefined, row, 0, `=${sumOfOnes(length)}`);
      expect(typeof wb.getCell(undefined, row, 0)?.value).toBe('number');
    }
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(formulasOf(await sheetXml(bytes))).toEqual([sumOfOnes(8192)]);
    expect(warnings).toEqual([
      'xlsx.package.sizeLimit: the formula of cell A2 on the sheet "Sheet1" has 8,193 characters, over the 8,192 a file holds, and was written as its value only.',
      'xlsx.package.sizeLimit: the formula of cell A3 on the sheet "Sheet1" has 9,999 characters, over the 8,192 a file holds, and was written as its value only.',
    ]);
    // what the file gives back: the formula of the first, the value of the others
    const back = new WorkbookImpl('back', 'Back');
    await importFromXlsx(bytes, back);
    expect(back.getCell(undefined, 0, 0)?.formula).toBe(`=${sumOfOnes(8192)}`);
    for (const row of [1, 2]) expect(back.getCell(undefined, row, 0)).toEqual({ value: wb.getCell(undefined, row, 0)?.value });
  });
});
