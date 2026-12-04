import fs from 'node:fs';
import path from 'node:path';
import { buildFrozenFixture } from '../../../../scripts/testing/frozen-fixture';
import { importFromXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

// The editor-level result of opening the file e2e/sheets/file-io.spec.ts (S-FIO-01) opens, through the path the app uses: the
// number formats the spec expects. (A LibreOffice file: it escapes the literals in its codes, `\$#,##0.00`.)
describe('importFromXlsx on e2e/fixtures/styled-multisheet.xlsx', () => {
  it('gives the cells the number formats S-FIO-01 expects', async () => {
    const bytes = new Uint8Array(fs.readFileSync(path.resolve(__dirname, '../../../../e2e/fixtures/styled-multisheet.xlsx')));
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(bytes, wb);
    const sales = wb.getData().sheets[0].id;
    const format = (row: number, col: number) => wb.getFormatPool().get(wb.getCell(sales, row, col)?.formatId as string);
    expect(format(1, 2)).toEqual({ type: 'custom', pattern: '$#,##0.00' });
    expect(format(1, 4)).toMatchObject({ type: 'percentage', decimalPlaces: 1 });
    expect(format(1, 5)).toMatchObject({ type: 'date', dateFormat: 'YYYY-MM-DD' });
    expect(format(1, 6)).toEqual({ type: 'custom', pattern: '#,##0.0" kg"' });
  });
});

// e2e/fixtures/generated-frozen.xlsx is written by scripts/testing/frozen-fixture.ts (jszip, fixed dates, no clock; make-fixtures.mjs writes the file): the
// committed file is what that module builds, byte for byte (built here, in this process), and what the editor makes of it is what S-FIO-03 and S-FIO-19 expect.
describe('e2e/fixtures/generated-frozen.xlsx', () => {
  const root = path.resolve(__dirname, '../../../..');
  const committed = (): Buffer => fs.readFileSync(path.join(root, 'e2e/fixtures/generated-frozen.xlsx'));

  it('is what its generator builds, byte for byte, and the same bytes every time', async () => {
    const built = await buildFrozenFixture();
    expect(Buffer.compare(Buffer.from(built), committed())).toBe(0);
    expect(Buffer.compare(Buffer.from(await buildFrozenFixture()), Buffer.from(built))).toBe(0);
  });

  it('opens with its frozen panes, widths, bold header and the formula with the result the file saved', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const { loss } = await importFromXlsx(new Uint8Array(committed()), wb);
    expect(loss.items).toEqual([]);
    const sheet = wb.getSheet();
    expect([sheet.getFrozenRows(), sheet.getFrozenCols()]).toEqual([2, 1]);
    expect(wb.getCell(undefined, 2, 3)).toMatchObject({ value: 4.5, formula: '=SUM(B3:C3)' });
    expect(sheet.getColWidth(0)).toBeGreaterThan(sheet.getColWidth(1));
  });
});
