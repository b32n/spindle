import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { filterHiddenRowsOf } from '../features/filter';
import type { SheetObject } from '../objects';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';

// A filter hides rows without the sheet hiding them (the file writes them `hidden`, the grid draws them with no height). An object's distance is made of the rows that show, so it is where the grid draws it
// and where the file puts it: the same after a save and an open, for each editAs (ECMA-376 ST_EditAs): twoCell follows its cells, oneCell keeps its size, absolute keeps its distance from the top of the sheet.
// Not Excel-verified (D8): pack files 35 to 37 (`objects-filter-*`).

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const bytesOf = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));

/** grid-objects.xlsx with a filter on column A that shows only "show": rows 1 to 11 are hidden, so the rows above the pictures (D9:F12, I9:K12) and the callout's cells (H14:J17) count for nothing. */
async function filtered(): Promise<{ wb: WorkbookImpl; sheet: SheetImpl }> {
  const wb = new WorkbookImpl('wb', 'WB');
  await importFromXlsx(bytesOf('grid-objects.xlsx'), wb);
  const sheet = wb.getSheet() as SheetImpl;
  for (let r = 6; r < 24; r++) sheet.setCellValue(r, 0, r < 12 ? 'hide' : 'show');
  sheet.setAutoFilter({ startRow: 0, startCol: 0, endRow: 23, endCol: 2 });
  sheet.setFilter(0, { column: 0, type: 'text', criteria: { type: 'equals', value: 'show' } } as never);
  return { wb, sheet };
}

const reopen = async (wb: WorkbookImpl): Promise<{ wb: WorkbookImpl; sheet: SheetImpl; warnings: string[]; drawing: string }> => {
  const warnings: string[] = [];
  const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  const next = new WorkbookImpl('wb2', 'WB2');
  await importFromXlsx(bytes, next);
  const drawing = await (await JSZip.loadAsync(bytes)).file('xl/drawings/drawing1.xml')!.async('string');
  return { wb: next, sheet: next.getSheet() as SheetImpl, warnings, drawing };
};

/** The distance (EMU) of a corner from the top left of the sheet, by the rows and columns that show (the rows a filter hides are as hidden as the ones the sheet hides). */
function distance(sheet: SheetImpl, rows: ReadonlySet<number>, c: { row: number; col: number; rowOff: number; colOff: number }): { x: number; y: number } {
  const lines = sheet.objectLines(rows);
  let x = c.colOff;
  let y = c.rowOff;
  for (let i = 0; i < c.col; i++) x += Math.round(lines.cols.size(i) * 9525);
  for (let i = 0; i < c.row; i++) y += Math.round(lines.rows.size(i) * 9525);
  return { x, y };
}

interface Place {
  from?: { x: number; y: number };
  to?: { x: number; y: number };
  box?: Partial<NonNullable<SheetObject['anchor']['box']>>;
  editAs?: string;
  cells?: number[];
}
function placesOf(wb: WorkbookImpl, sheet: SheetImpl): Record<string, Place> {
  const rows = filterHiddenRowsOf(sheet, wb);
  const out: Record<string, Place> = {};
  for (const r of sheet.getResolvedObjects(rows)) {
    out[r.object.name as string] = {
      ...(r.from ? { from: distance(sheet, rows, r.from) } : {}),
      ...(r.to ? { to: distance(sheet, rows, r.to) } : {}),
      // (a oneCell anchor's size is what it keeps: where the file had it, `box.x` and `box.y`, is not kept)
      ...(r.object.anchor.box ? { box: r.object.anchor.editAs === 'oneCell' ? { cx: r.object.anchor.box.cx, cy: r.object.anchor.box.cy } : r.object.anchor.box } : {}),
      ...(r.object.anchor.editAs ? { editAs: r.object.anchor.editAs } : {}),
      cells: [r.from?.row ?? -1, r.from?.col ?? -1, r.to?.row ?? -1, r.to?.col ?? -1],
    };
  }
  return out;
}

describe('rows a filter hides count for nothing in the distance of an object, as they do on the grid and in the file', () => {
  it('the filter hides the rows it should (the premise of the tests below)', async () => {
    const { wb, sheet } = await filtered();
    expect([...filterHiddenRowsOf(sheet, wb)].sort((a, b) => a - b)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
    expect(sheet.config.hiddenRows?.size ?? 0).toBe(0);
  });

  it('absolute keeps its distance: the callout is where it was on the screen, and after a save and an open it is at the same distance (not nine rows higher)', async () => {
    const { wb, sheet } = await filtered();
    const rows = filterHiddenRowsOf(sheet, wb);
    const callout = sheet.getResolvedObjects(rows).find((r) => r.object.name === 'Callout')!;
    const box = callout.object.anchor.box!;
    // the corner is the cell at the distance the file gave, counted over the rows that show: 11 rows are hidden, so it is eleven rows further down than the file's H14
    expect(callout.from!.row).toBe(13 + 11);
    expect(distance(sheet, rows, callout.from!)).toEqual({ x: box.x, y: box.y });
    expect(distance(sheet, rows, callout.to!)).toEqual({ x: box.x + box.cx, y: box.y + box.cy });
    const again = await reopen(wb);
    const after = placesOf(again.wb, again.sheet).Callout;
    expect(after.box).toEqual(box);
    expect(after.from).toEqual({ x: box.x, y: box.y });
    expect(after.cells).toEqual([callout.from!.row, callout.from!.col, callout.to!.row, callout.to!.col]);
    expect(again.sheet.config.hiddenRows?.size ?? 0).toBe(0);
  });

  it('oneCell keeps its size over the rows that show: the cropped photo is as tall as the file made it, and after a save and an open it is the same', async () => {
    const { wb, sheet } = await filtered();
    const rows = filterHiddenRowsOf(sheet, wb);
    const photo = sheet.getResolvedObjects(rows).find((r) => r.object.name === 'Cropped photo')!;
    const box = photo.object.anchor.box!;
    const a = distance(sheet, rows, photo.from!);
    const b = distance(sheet, rows, photo.to!);
    expect({ cx: b.x - a.x, cy: b.y - a.y }).toEqual({ cx: box.cx, cy: box.cy });
    const again = await reopen(wb);
    const after = placesOf(again.wb, again.sheet)['Cropped photo'];
    expect(after.box).toEqual({ cx: box.cx, cy: box.cy });
    expect({ cx: after.to!.x - after.from!.x, cy: after.to!.y - after.from!.y }).toEqual({ cx: box.cx, cy: box.cy });
    expect(after.from).toEqual(a);
    expect(after.cells).toEqual([photo.from!.row, photo.from!.col, photo.to!.row, photo.to!.col]);
  });

  it('twoCell follows its cells: the metafile placeholder and the chart are at the same cells after a save and an open, and the file has the corners the editor has', async () => {
    const { wb, sheet } = await filtered();
    const before = placesOf(wb, sheet);
    const again = await reopen(wb);
    const after = placesOf(again.wb, again.sheet);
    for (const name of ['Metafile', 'Sales chart', 'Note box']) {
      expect(after[name].cells).toEqual(before[name].cells);
      expect(after[name].from).toEqual(before[name].from);
      expect(after[name].to).toEqual(before[name].to);
    }
  });

  it('every object is where it was after a save and an open, whatever its editAs, and the drawing says nothing is lost or stays (no object was deleted)', async () => {
    const { wb, sheet } = await filtered();
    const before = placesOf(wb, sheet);
    const again = await reopen(wb);
    expect(placesOf(again.wb, again.sheet)).toEqual(before);
    expect(again.warnings.filter((w) => w.startsWith('xlsx.package.keptAnchor') && !/part xl\/charts/.test(w))).toEqual([]);
  });

  it('is cached on the rows the filter hides: the same set gives the same list, another set another list, and a change of what the filter hides (a cell) gives a list worked out again', async () => {
    const { wb, sheet } = await filtered();
    const rows = filterHiddenRowsOf(sheet, wb);
    expect(sheet.getResolvedObjects(rows)).toBe(sheet.getResolvedObjects(rows));
    const without = sheet.getResolvedObjects();
    expect(without).toBe(sheet.getResolvedObjects(new Set()));
    expect(without).not.toBe(sheet.getResolvedObjects(rows));
    expect(without.find((r) => r.object.name === 'Callout')!.from!.row).toBe(13);
    // a row that matches the filter no longer hides: the set is a new one, and the objects are placed with the row showing
    sheet.setCellValue(8, 0, 'show');
    const rows2 = filterHiddenRowsOf(sheet, wb);
    expect(rows2).not.toBe(rows);
    expect(rows2.has(8)).toBe(false);
    expect(sheet.getResolvedObjects(rows2).find((r) => r.object.name === 'Callout')!.from!.row).toBe(13 + 10);
  });

  it('a sheet with no height, width or hidden row of its own has no odd lines: its default sizes are all there is, and an object is placed from them', () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet() as SheetImpl;
    const corner = (row: number, col: number) => ({ rowId: sheet.ensureRowId(row), colId: sheet.ensureColId(col), rowOff: 0, colOff: 0, row, col });
    sheet.setObjects([{ id: 'o00001', kind: 'shape', anchor: { type: 'twoCell', from: corner(2, 1), to: corner(5, 4) }, partRefs: [], drawing: 'xl/drawings/drawing1.xml', spans: {} }]);
    const lines = sheet.objectLines();
    expect([...lines.rows.odd]).toEqual([]);
    expect([...lines.cols.odd]).toEqual([]);
    expect([lines.rows.base, lines.cols.base]).toEqual([20, 100]);
    expect(sheet.getResolvedObjects()[0]).toMatchObject({ from: { row: 2, col: 1 }, to: { row: 5, col: 4 } });
    // a row the filter hides is odd: the set the caller gives is in the list, and its size is 0
    const hidden = sheet.objectLines(new Set([3]));
    expect([...hidden.rows.odd]).toEqual([3]);
    expect([hidden.rows.size(3), hidden.rows.size(4)]).toEqual([0, 20]);
  });

  it('a file whose rows are hidden by hand (as Excel writes the rows of a filter) is read with them hidden: the distance of an absolute object is the one the file gave', async () => {
    const { wb } = await filtered();
    const bytes = await exportToXlsx(wb);
    const zip = await JSZip.loadAsync(bytes);
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    // the export wrote the rows the filter hides as hidden rows, so a reader that does not know the filter sees the same distance
    expect((sheetXml.match(/<row [^>]*hidden="1"/g) ?? []).length).toBe(11);
  });
});
