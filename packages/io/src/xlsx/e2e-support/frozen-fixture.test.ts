import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { importXlsx } from '../reader';
import { buildFrozenFixture } from './frozen-fixture';

// e2e/fixtures/generated-frozen.xlsx (S-FIO-03 and S-FIO-19 open it) is what this builder writes, byte for byte, and the same bytes every time.

describe('the builder of e2e/fixtures/generated-frozen.xlsx', () => {
  it('builds the committed file, byte for byte, and the same bytes every time', async () => {
    const built = await buildFrozenFixture();
    expect(Buffer.compare(Buffer.from(built), readFileSync(resolve(__dirname, '../../../../../e2e/fixtures/generated-frozen.xlsx')))).toBe(0);
    expect(Buffer.compare(Buffer.from(await buildFrozenFixture()), Buffer.from(built))).toBe(0);
  });

  it('builds a package of one sheet with frozen panes, widths, the bold header and the formula with the result the file saved', async () => {
    const result = await importXlsx(await buildFrozenFixture());
    expect(result.sheets).toHaveLength(1);
    const sheet = result.sheets[0];
    expect(sheet).toMatchObject({ name: 'Frozen', frozenRows: 2, frozenCols: 1 });
    expect(sheet.cells.get('0:0')).toMatchObject({ value: 'Frozen header', style: { bold: true } });
    expect(sheet.cells.get('2:3')).toMatchObject({ formula: 'SUM(B3:C3)', value: 4.5 });
    expect(sheet.cells.get('2:2')?.numberFormat).toMatchObject({ code: '0.00' });
    expect(sheet.cells.size).toBe(3 + 3 + 38 * 3 + 1);
  });
});
