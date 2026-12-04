import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetCell, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { importFromXlsx } from './xlsx';
import { filtersIn } from './xlsx-filters';
import { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';

// The editor's limit lowered to 10 checks (rows times filtered columns), so a real file reaches it.
jest.mock('../features/filter', () => {
  const actual = jest.requireActual('../features/filter');
  const limit = (columns: number): number => (columns < 1 ? 0 : Math.floor(10 / columns));
  return { ...actual, MAX_FILTER_EVALUATIONS: 10, filterRowLimit: limit, filterRowsPast: (rows: number, columns: number) => (columns < 1 ? 0 : Math.max(0, rows - limit(columns))) };
});

const values = (...v: string[]) => ({ kind: 'values' as const, values: v });

async function pack(rows: number, extra: Partial<SpreadsheetSheet>): Promise<Uint8Array> {
  const cells = new Map<string, SpreadsheetCell>();
  for (let r = 0; r <= rows; r++) {
    cells.set(`${r}:0`, { value: r === 0 ? 'H' : r % 2 ? 'a' : 'b' });
    cells.set(`${r}:1`, { value: r === 0 ? 'N' : r });
  }
  return exportXlsx({ sheets: [{ name: 'Data', cells, ...extra }] });
}

describe('a file filter over more rows than the editor checks', () => {
  it('is reported with the rows left unfiltered, and the rows the file hid past the limit stay hidden by hand', async () => {
    // 2 filtered columns: 5 data rows are checked; the file has 8 data rows, hides the "b" rows (2, 4, 6, 8) as a filter does
    const bytes = await pack(8, {
      autoFilter: { range: { startRow: 0, startCol: 0, endRow: 8, endCol: 1 }, columns: [{ column: 0, criteria: values('a') }, { column: 1, criteria: { kind: 'custom', items: [{ operator: 'greaterThanOrEqual', value: '0' }] } }] },
      hiddenRows: new Set([2, 4, 6, 8]),
    });
    const wb = new WorkbookImpl('w', 'W');
    const { loss } = await importFromXlsx(bytes, wb);
    const item = loss.items.find((i) => i.label.startsWith('filtered row(s) past the limit'));
    expect(item).toMatchObject({ id: 'xlsx.package.sizeLimit', count: 3, state: 'approximated' });
    expect(item?.effect).toContain('in 1 filter(s) of the file the last 3 data row(s) are not checked');
    const sheet = wb.getSheet() as SheetImpl;
    // rows 2 and 4 are explained by the filter (hidden by it, not by hand), 6 and 8 are past the limit: hidden by hand
    expect(sheet.isRowHidden(2)).toBe(false);
    expect(sheet.isRowHidden(4)).toBe(false);
    expect(sheet.isRowHidden(6)).toBe(true);
    expect(sheet.isRowHidden(8)).toBe(true);
    expect(sheet.isRowHidden(3)).toBe(false);
  });

  it('is not reported when every row is checked', async () => {
    const bytes = await pack(4, { autoFilter: { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 1 }, columns: [{ column: 0, criteria: values('a') }] } });
    const { loss } = await importFromXlsx(bytes, new WorkbookImpl('w', 'W'));
    expect(loss.items.some((i) => i.label.startsWith('filtered row(s) past the limit'))).toBe(false);
  });

  it('filtersIn counts the rows past the limit', () => {
    const sheet: SpreadsheetSheet = { name: 'S', cells: new Map(), autoFilter: { range: { startRow: 0, startCol: 0, endRow: 20, endCol: 0 }, columns: [{ column: 0, criteria: { kind: 'custom', items: [{ operator: 'equal', value: 'a*' }] } }] } };
    expect(filtersIn(sheet, 100, 5).rowsPast).toBe(10);
  });
});
