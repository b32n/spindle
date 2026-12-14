import fs from 'node:fs';
import path from 'node:path';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';
import { FilterManager } from '../features/filter';
// The structural check of the notes the writer produces (io/src/xlsx/validate-package.ts) is a test aid: no bundle contains it, and the io tsconfig
// leaves it out, so not even its declaration ships. It is imported from the io source on purpose: the round trips here are where the sheets-core
// export meets the real writer, and a copy would drift from the writer's own tests.
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';

const ROOT = path.resolve(__dirname, '../../../..');
const DUMP_ROWS = 12;
const DUMP_COLS = 8;

const lineOf = (wb: WorkbookImpl, line: { styleId?: string; formatId?: string } | undefined): unknown =>
  line && { style: line.styleId && wb.getStylePool().get(line.styleId), format: line.formatId && wb.getFormatPool().get(line.formatId) };

/** The model the way e2e/support/sheets-dump.ts reads it in the browser: what S-FIO-04 compares between the first open and the re-open. */
function dumpWorkbook(wb: WorkbookImpl): unknown {
  const names = (wb.getData().names ?? []).map((n) => ({ ...n, scope: n.scope === undefined ? undefined : wb.getSheet(n.scope).name }));
  return wb.getData().sheets.map((sd) => {
    const sheet = wb.getSheet(sd.id)!;
    const cells: Record<string, unknown> = {};
    for (let r = 0; r < DUMP_ROWS; r++) {
      for (let c = 0; c < DUMP_COLS; c++) {
        const cell = wb.getCell(sd.id, r, c);
        if (!cell) continue;
        const out: Record<string, unknown> = { value: wb.getCellCalculatedValue(sd.id, r, c) ?? cell.value ?? null };
        if (cell.formula) out.formula = cell.formula;
        if (cell.cachedOnly) out.cachedOnly = true;
        if (cell.arraySpan) out.arraySpan = cell.arraySpan;
        // S10: the link, as e2e/support/sheets-dump.ts reads it
        if (cell.hyperlink) out.hyperlink = cell.hyperlink;
        if (cell.styleId) out.style = wb.getStylePool().get(cell.styleId);
        if (cell.formatId) out.format = wb.getFormatPool().get(cell.formatId);
        if (out.value !== null || out.formula || out.style || out.format || out.hyperlink) cells[`${String.fromCharCode(65 + c)}${r + 1}`] = out;
      }
    }
    return {
      name: sd.name,
      cells,
      merges: sheet.getMergedRegions().map((m) => [m.startRow, m.startCol, m.endRow, m.endCol]),
      frozen: { rows: sheet.getFrozenRows(), cols: sheet.getFrozenCols() },
      colWidths: Array.from({ length: DUMP_COLS }, (_, c) => sheet.getColWidth(c)),
      // S6: the sheet's default sizes and the default formats of its columns and rows
      defaults: { colWidth: sheet.config.defaultColWidth, rowHeight: sheet.config.defaultRowHeight },
      colFormats: Array.from({ length: DUMP_COLS }, (_, c) => lineOf(wb, sheet.getColFormat(c))),
      rowFormats: Array.from({ length: DUMP_ROWS }, (_, r) => lineOf(wb, sheet.getRowFormat(r))),
      // S7: the same fields e2e/support/sheets-dump.ts reads
      properties: { visibility: sheet.getVisibility(), tabColor: sheet.getTabColor(), zoom: sheet.getZoom(), showGridLines: sheet.getShowGridLines(), rtl: sheet.isRtl(), date1904: wb.date1904 },
      calcSettings: wb.calcSettings,
      // S8: the defined names, as e2e/support/sheets-dump.ts reads them
      names,
      // S10: the filter, its criteria, the sort and the hidden rows, as e2e/support/sheets-dump.ts reads them
      filter: (() => {
        const filters = sheet.getFilters();
        const hidden = FilterManager.getHiddenRows(sheet, filters);
        const af = sheet.getAutoFilter();
        const range = (r: { startRow: number; startCol: number; endRow: number; endCol: number } | undefined) =>
          r && `${String.fromCharCode(65 + r.startCol)}${r.startRow + 1}:${String.fromCharCode(65 + r.endCol)}${r.endRow + 1}`;
        return {
          range: range(af?.range),
          incomplete: af?.incomplete,
          columns: [...filters.entries()].sort((a, b) => a[0] - b[0]).map(([col, f]) => ({
            column: String.fromCharCode(65 + col),
            criteria: f.criteria.type === 'custom' ? { type: 'custom', values: [...f.criteria.values].map(String).sort() } : f.criteria,
          })),
          sortOrder: sheet.getSortOrder(),
          sortRange: range(sheet.getSortRegion()),
          hiddenRows: Array.from({ length: DUMP_ROWS }, (_, r) => r).filter((r) => sheet.isRowHidden(r) || hidden.has(r)).map((r) => r + 1),
        };
      })(),
      // S17: the conditional formats where they are now, as e2e/support/sheets-dump.ts reads them (the rule without its id, ranges and anchor ids, the anchor as the cell it is at, a tree as `true`)
      ...(sheet.getConditionalFormats().length === 0
        ? {}
        : {
            conditionalFormats: sheet.getConditionalFormats().map(({ rule, ranges, anchor }) => {
              const { id: _id, ranges: _ranges, anchor: _anchor, ...rest } = rule;
              return { ranges: ranges.map((r) => [r.startRow, r.startCol, r.endRow, r.endCol]), anchor: [anchor.row, anchor.col], rule: JSON.parse(JSON.stringify(rest, (k, v) => (k === 'ast' ? true : v))) };
            }),
          }),
      // S9: the comment threads, as e2e/support/sheets-dump.ts reads them
      threads: sheet.comments.getThreads().map((t) => ({
        cell: `${String.fromCharCode(65 + (sheet.getColIndex(t.anchor.colId) as number))}${(sheet.getRowIndex(t.anchor.rowId) as number) + 1}`,
        status: t.status,
        comments: t.comments.map((c) => [c.authorName, c.body]),
      })),
    };
  });
}

const read = (...parts: string[]) => new Uint8Array(fs.readFileSync(path.join(ROOT, ...parts)));

const e2eFixtures = fs.readdirSync(path.join(ROOT, 'e2e/fixtures')).filter((f) => f.endsWith('.xlsx'));
// The corpus files the editor opens whole: the edge-* files are refused or empty by design (see fixtures/xlsx/README.md).
const corpusFixtures = fs.readdirSync(path.join(ROOT, 'fixtures/xlsx')).filter((f) => f.endsWith('.xlsx') && !f.startsWith('edge-'));

describe('open -> export -> re-open', () => {
  const cases: Array<[string, () => Uint8Array]> = [
    ...e2eFixtures.map((f): [string, () => Uint8Array] => [`e2e/fixtures/${f}`, () => read('e2e/fixtures', f)]),
    ...corpusFixtures.map((f): [string, () => Uint8Array] => [`fixtures/xlsx/${f}`, () => read('fixtures/xlsx', f)]),
  ];

  it('finds the fixtures', () => {
    expect(e2eFixtures).toEqual(expect.arrayContaining(['styled-multisheet.xlsx', 'generated-frozen.xlsx']));
    expect(corpusFixtures.length).toBeGreaterThan(10);
  });

  // Every file is the same model after the round trip (a threaded comment too, since S14, and the filters and sorts by colour, since L7).
  it.each(cases)('%s: the re-opened model equals the first open (what S-FIO-04 asserts in the browser)', async (_name, bytes) => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(bytes(), wb);
    const first = dumpWorkbook(wb);
    const second = new WorkbookImpl('wb', 'WB');
    const exported = await exportToXlsx(wb);
    // (the package written for every fixture: notes, drawings, relationships, content types, sheet order)
    expect(await validateXlsxPackage(exported)).toEqual([]);
    await importFromXlsx(exported, second);
    expect(dumpWorkbook(second)).toEqual(first);
  });

  it('comments.xlsx: the threaded comment reads back as the thread it was (replies, dates), and the model is stable from then on', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(read('fixtures/xlsx/comments.xlsx'), wb);
    const first = dumpWorkbook(wb) as Array<{ threads: unknown[] }>;
    const second = new WorkbookImpl('wb', 'WB');
    const exported = await exportToXlsx(wb);
    expect(await validateXlsxPackage(exported)).toEqual([]);
    await importFromXlsx(exported, second);
    const again = dumpWorkbook(second) as Array<{ threads: unknown[] }>;
    expect(again).toEqual(first);
    expect(again[0].threads[2]).toEqual({ cell: 'C4', status: 'open', comments: [['Reviewer One', 'Please confirm this figure.'], ['Reviewer Two', 'Confirmed.']] });
    const third = new WorkbookImpl('wb', 'WB');
    const reexported = await exportToXlsx(second);
    expect(await validateXlsxPackage(reexported)).toEqual([]);
    await importFromXlsx(reexported, third);
    expect(dumpWorkbook(third)).toEqual(again);
  });

  it('filters-sort.xlsx: the filter, its criteria (the filter by a colour whose format the file lacks among them), the sort by colour and the hidden rows come back, and the model is stable from then on', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(read('fixtures/xlsx/filters-sort.xlsx'), wb);
    const first = dumpWorkbook(wb) as Array<{ filter: { columns: Array<{ column: string }> } }>;
    const second = new WorkbookImpl('wb', 'WB');
    const exported = await exportToXlsx(wb);
    expect(await validateXlsxPackage(exported)).toEqual([]);
    await importFromXlsx(exported, second);
    const again = dumpWorkbook(second) as typeof first;
    expect(first[2].filter.columns.map((c) => c.column)).toEqual(['B', 'C', 'D', 'E', 'F', 'G']);
    expect(again).toEqual(first);
    const extras = (w: WorkbookImpl) => w.getSheet(w.getSheetIdByName('Extras') as string);
    expect(extras(second).getSortExtra()).toEqual({ conditions: [{ column: 1, sortBy: 'cellColor' }] });
    const third = new WorkbookImpl('wb', 'WB');
    const reexported = await exportToXlsx(second);
    expect(await validateXlsxPackage(reexported)).toEqual([]);
    await importFromXlsx(reexported, third);
    expect(dumpWorkbook(third)).toEqual(again);
  });

  it('filters-colour.xlsx: the filters by the colour of a fill and of a font, the sorts by colour, icon and custom list, with their colours, come back, and the model is stable from then on', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(read('fixtures/xlsx/filters-colour.xlsx'), wb);
    const second = new WorkbookImpl('wb', 'WB');
    const exported = await exportToXlsx(wb);
    expect(await validateXlsxPackage(exported)).toEqual([]);
    await importFromXlsx(exported, second);
    expect(dumpWorkbook(second)).toEqual(dumpWorkbook(wb));
    const sheet = (w: WorkbookImpl, name: string) => w.getSheet(w.getSheetIdByName(name) as string);
    const colours = [...sheet(second, 'By colour').getFilters()].map(([c, f]) => [c, f.criteria.type === 'extra' ? f.criteria.spec : undefined]);
    expect(colours).toEqual([[1, { kind: 'color', cellColor: true, color: '#ff0000' }], [3, { kind: 'color', cellColor: false, color: '#0000ff' }]]);
    expect(sheet(second, 'By colour').getSortExtra()).toEqual({
      conditions: [
        { column: 1, sortBy: 'cellColor', color: '#ff0000' },
        { column: 3, descending: true, sortBy: 'fontColor', color: '#0000ff' },
      ],
    });
    expect(sheet(second, 'By icon and list').getSortExtra()).toEqual({
      caseSensitive: true,
      conditions: [
        { column: 1, sortBy: 'icon', iconSet: '3Arrows', iconId: 0 },
        { column: 0, descending: true, customList: 'High,Medium,Low' },
      ],
    });
    expect(sheet(second, 'By icon and list').getSortRegion()).toEqual({ startRow: 1, startCol: 0, endRow: 3, endCol: 1 });
    const third = new WorkbookImpl('wb', 'WB');
    const reexported = await exportToXlsx(second);
    expect(await validateXlsxPackage(reexported)).toEqual([]);
    await importFromXlsx(reexported, third);
    expect(dumpWorkbook(third)).toEqual(dumpWorkbook(second));
  });

  it('keeps no explicit default text rotation (a file that says textRotation="0" is the same style as one that says nothing)', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(read('e2e/fixtures/styled-multisheet.xlsx'), wb);
    const sales = wb.getData().sheets[0].id;
    const style = wb.getStylePool().get(wb.getCell(sales, 0, 0)!.styleId as string);
    expect(style).toMatchObject({ textAlign: 'center', verticalAlign: 'bottom' });
    expect(style).not.toHaveProperty('textRotation');
  });
});

describe('importing the same file twice', () => {
  it.each([['e2e/fixtures', 'styled-multisheet.xlsx'], ['e2e/fixtures', 'generated-frozen.xlsx'], ['fixtures/xlsx', 'styles-basic.xlsx']])(
    '%s/%s: into one workbook and into fresh ones, the model and the loss report are identical (no state is shared between imports)',
    async (dir, file) => {
      const bytes = read(dir, file);
      const shared = new WorkbookImpl('wb', 'WB');
      const runs: Array<{ model: string; loss: string }> = [];
      for (let i = 0; i < 3; i++) {
        const { loss } = await importFromXlsx(bytes, shared);
        runs.push({ model: JSON.stringify(dumpWorkbook(shared)), loss: JSON.stringify(loss) });
      }
      const fresh = new WorkbookImpl('wb', 'WB');
      const { loss } = await importFromXlsx(bytes, fresh);
      runs.push({ model: JSON.stringify(dumpWorkbook(fresh)), loss: JSON.stringify(loss) });
      for (const run of runs) expect(run).toEqual(runs[0]);
    }
  );
});
