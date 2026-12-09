import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { validateXlsxPackage } from '../../../io/src/xlsx/validate-package';
import { KEPT_ANCHOR_ID } from '../kept-resolve';
import type { SheetObject } from '../objects';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { importXlsx } from '../../../io/src/xlsx/reader';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { anchorSheets, objectNoteLines } from './xlsx-opaque';

// The objects of a kept drawing through the XLSX adapter (S16): read from the file, moved with their cells by inserts, deletes, hidden rows, resizes, sorts and undo, written back with
// the anchors where the cells are now, and told when they cannot follow. The reading of a drawing is in io; what is tested here is the model and the export.

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));

async function opened(name: string, options?: Parameters<typeof importFromXlsx>[2]): Promise<{ wb: WorkbookImpl; loss: Awaited<ReturnType<typeof importFromXlsx>>['loss']; sheet: SheetImpl }> {
  const wb = new WorkbookImpl('wb', 'WB');
  const { loss } = await importFromXlsx(load(name), wb, options);
  return { wb, loss, sheet: wb.getSheet() as SheetImpl };
}

interface Saved {
  zip: JSZip;
  warnings: string[];
  drawing: string;
}
async function save(wb: WorkbookImpl): Promise<Saved> {
  const warnings: string[] = [];
  const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  const zip = await JSZip.loadAsync(bytes);
  return { zip, warnings, drawing: await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string') };
}
const kept = (warnings: string[]): string[] => warnings.filter((m) => m.startsWith(KEPT_ANCHOR_ID));
const MOVED = 'the rows or columns it covered were all deleted, so it moved to the first row and column after them and kept its size (it is at the cells where it would have gone, and follows what is inserted there)';

/** The `[col, row]` of each anchor corner of a drawing's text (`from`, then `to`), by the name of the object in the anchor; an absolute anchor has none. */
function corners(drawing: string): Record<string, Array<[number, number]>> {
  const out: Record<string, Array<[number, number]>> = {};
  for (const anchor of drawing.matchAll(/<xdr:(?:one|two|absolute)(?:Cell)?Anchor\b.*?<\/xdr:(?:one|two|absolute)(?:Cell)?Anchor>/g)) {
    const name = /<xdr:cNvPr [^>]*name="([^"]*)"/.exec(anchor[0])![1];
    out[name] = [...anchor[0].matchAll(/<xdr:(?:from|to)><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/g)].map((m): [number, number] => [Number(m[1]), Number(m[2])]);
  }
  return out;
}
const original = async (name: string): Promise<string> => (await JSZip.loadAsync(load(name))).file('xl/drawings/drawing1.xml')!.async('string');
const at = (sheet: SheetImpl, name: string) => sheet.getResolvedObjects().find((r) => r.object.name === name)!;

describe('reading the objects of grid-objects.xlsx', () => {
  it('models each object of the drawing with its kind, its place, its alternative text and the verdict on its picture', async () => {
    const { sheet } = await opened('grid-objects.xlsx');
    expect(sheet.getObjects().map((o) => [o.kind, o.name, o.alt, o.anchor.type, o.image?.shown ?? null])).toEqual([
      ['image', 'Red square', 'Red square', 'oneCell', true],
      ['image', 'Cropped photo', 'Cropped photo', 'twoCell', true],
      ['image', 'Hostile SVG', 'Hostile SVG', 'oneCell', true],
      ['image', 'Metafile', 'Metafile', 'twoCell', false],
      ['image', 'Corner GIF', 'Corner GIF', 'absolute', true],
      ['chart', 'Sales chart', 'Sales by region', 'twoCell', null],
      ['shape', 'Callout', 'Callout (shape)', 'twoCell', null],
      ['textbox', 'Note box', 'Note box (shape)', 'twoCell', null],
    ]);
    const emf = sheet.getObjects()[3];
    expect(emf.image).toEqual({ format: 'emf', shown: false, why: 'format' });
    expect(sheet.getObjects()[1].crop).toEqual({ l: 0.1, t: 0.2, r: 0.1, b: 0.05 });
    expect(sheet.getObjects()[5].partRefs.map((p) => p.name)).toEqual(['xl/charts/chart1.xml']);
    // (the drawing was read and nothing is left over: told as 0, not as a drawing nobody read)
    expect(sheet.config.objectsRest).toBe(0);
    // anchored by stable ids, and resolved to the cells they are at
    expect(sheet.getResolvedObjects().map((r) => [r.object.name, r.from && [r.from.row, r.from.col], r.to && [r.to.row, r.to.col]])).toEqual([
      ['Red square', [8, 1], undefined],
      ['Cropped photo', [8, 3], [11, 5]],
      ['Hostile SVG', [8, 6], undefined],
      ['Metafile', [8, 8], [11, 10]],
      ['Corner GIF', undefined, undefined],
      ['Sales chart', [13, 1], [25, 6]],
      ['Callout', [13, 7], [16, 9]],
      ['Note box', [18, 7], [21, 10]],
    ]);
  });

  it('reports what is kept and not drawn under the ids it has had, and what is drawn is not a loss', async () => {
    const { loss } = await opened('grid-objects.xlsx');
    const items = Object.fromEntries(loss.items.map((i) => [i.id, i]));
    expect(items['xlsx.images']).toMatchObject({ count: 1, state: 'kept' });
    expect(items['xlsx.images'].effect).toMatch(/not drawn/);
    expect(items['xlsx.charts']).toMatchObject({ count: 1, state: 'kept' });
    expect(items['xlsx.charts'].effect).toMatch(/Chart \(kept, not editable\)/);
    expect(items[KEPT_ANCHOR_ID]).toBeUndefined();
    expect(loss.items.some((i) => i.state === 'lost' && /image|chart|shape/i.test(i.label))).toBe(false);
  });

  it('writes the drawing back byte for byte when nothing moved, with nothing told', async () => {
    const { wb } = await opened('grid-objects.xlsx');
    const out = await save(wb);
    expect(out.drawing).toBe(await original('grid-objects.xlsx'));
    expect(kept(out.warnings)).toEqual([]);
  });

  it('says in the indicator how many anchors of the drawing are kept as written and neither drawn nor moved', async () => {
    const { wb } = await opened('grid-objects.xlsx', { limits: { maxObjects: 6 } });
    expect(wb.getPreservedContent().sheets[0].items.slice(-1)[0]).toEqual({ label: 'drawing objects that are kept as written, not drawn or moved', count: 2 });
  });

  it('lists what it keeps for the editor’s indicator by what is in the drawing, with the pictures shown read only', async () => {
    const { wb } = await opened('grid-objects.xlsx');
    const sheet = wb.getPreservedContent().sheets[0];
    expect(sheet.items).toEqual([
      { label: 'pictures (shown, not editable)', count: 4 },
      { label: 'pictures (kept, not drawn)', count: 1 },
      { label: 'charts (kept, not editable)', count: 1 },
      { label: 'shapes (kept, not editable)', count: 1 },
      { label: 'text boxes (kept, not editable)', count: 1 },
    ]);
  });
});

describe('objects move with their cells', () => {
  it('follows an insert of rows and columns before it, inside it (it grows) and after it (it stays)', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const before = corners(await original('grid-objects.xlsx'));
    sheet.insertRows(5, 2);
    sheet.insertCols(0, 1);
    const moved = corners((await save(wb)).drawing);
    // every anchor of the drawing that has cells: two rows and one column further (all of them are below row 5 and right of column 0); the absolute one does not move
    expect(Object.keys(moved)).toEqual(Object.keys(before));
    // (the callout is editAs absolute: it does not move)
    for (const [name, list] of Object.entries(before)) expect(moved[name]).toEqual(name === 'Callout' ? list : list.map(([c, r]) => [c + 1, r + 2]));
    expect(moved['Corner GIF']).toEqual([]);
  });

  it('keeps the size of a two-cell picture that says oneCell and does not move or size one that says absolute, when rows and columns are inserted inside them; the others grow', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    expect(sheet.getObjects().map((o) => [o.name, o.anchor.editAs ?? null]).filter(([, e]) => e !== null)).toEqual([['Cropped photo', 'oneCell'], ['Callout', 'absolute']]);
    const base = corners(await original('grid-objects.xlsx'));
    // row 9 (0-based) is inside "Cropped photo" and "Metafile" (rows 8 to 11); row 14 is inside the chart and the callout; column 9 is inside "Metafile" and the callout
    sheet.insertRows(9, 2);
    sheet.insertRows(16, 3);
    sheet.insertCols(9, 1);
    const out = await save(wb);
    const moved = corners(out.drawing);
    // oneCell: the corners are where the file had them in the rows and columns (the insert is below its top and left, inside its extent), so the object has the size it had
    expect(moved['Cropped photo']).toEqual(base['Cropped photo']);
    // twoCell (the default): the bottom right corner moved with its cells
    expect(moved['Metafile']).toEqual([base['Metafile'][0], [11, 13]]);
    // absolute: where the file had it, though the rows and a column were inserted inside its cells
    expect(moved['Callout']).toEqual(base['Callout']);
    expect(kept(out.warnings).filter((l) => !/part xl\/charts\/chart1\.xml/.test(l))).toEqual([]);
    // the text of the anchors that did not move is the file's, byte for byte
    for (const name of ['Cropped photo', 'Callout']) {
      const anchor = (text: string): string => new RegExp(`<xdr:twoCellAnchor[^>]*>(?:(?!</xdr:twoCellAnchor>)[\\s\\S])*name="${name}"[\\s\\S]*?</xdr:twoCellAnchor>`).exec(text)![0];
      expect(anchor(out.drawing)).toBe(anchor(await original('grid-objects.xlsx')));
    }
  });

  it('moves a oneCell picture with its top left cell when rows and columns are inserted before it, and keeps its extent', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    sheet.insertRows(0, 4);
    sheet.insertCols(0, 2);
    const base = corners(await original('grid-objects.xlsx'));
    expect(corners((await save(wb)).drawing)['Cropped photo']).toEqual(base['Cropped photo'].map(([c, r]) => [c + 2, r + 4]));
    // a row deleted inside it: the corners are still the cells of the file (three rows tall as before) for the rows that stay
    sheet.deleteRows(4 + 9, 1);
    const photo = at(sheet, 'Cropped photo');
    expect([photo.from?.row, photo.to?.row]).toEqual([12, 15]);
  });

  it('makes an object taller when rows are inserted inside it, and leaves it when they are inserted below it', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const base = corners(await original('grid-objects.xlsx'));
    // row 20 is inside the chart (rows 13 to 25) and inside the text box (rows 18 to 21)
    sheet.insertRows(20, 3);
    sheet.insertRows(40, 1);
    const grown = corners((await save(wb)).drawing);
    expect(grown['Sales chart']).toEqual([base['Sales chart'][0], [base['Sales chart'][1][0], 28]]);
    expect(grown['Note box']).toEqual([base['Note box'][0], [base['Note box'][1][0], 24]]);
    const unchanged = Object.keys(base).filter((n) => n !== 'Sales chart' && n !== 'Note box');
    expect(Object.fromEntries(unchanged.map((n) => [n, grown[n]]))).toEqual(Object.fromEntries(unchanged.map((n) => [n, base[n]])));
  });

  it('follows a delete before it, and a delete of a corner moves the corner onto the line that stays (the object shrinks)', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    sheet.deleteRows(0, 2);
    expect(corners((await save(wb)).drawing)['Metafile']).toEqual([[8, 6], [10, 9]]);
    // the first row of "Metafile" (now row 6) is deleted: its top corner is the next row, which is now at 6; the placeholder is two rows tall instead of three
    sheet.deleteRows(6, 1);
    const metafile = at(sheet, 'Metafile');
    expect(metafile.stays).toBeUndefined();
    expect([metafile.from?.row, metafile.to?.row]).toEqual([6, 8]);
    const out = await save(wb);
    expect(corners(out.drawing)['Metafile']).toEqual([[8, 6], [10, 8]]);
    // (the series of the chart name the two rows that were deleted: those are told, the objects are not; the two pictures of one cell each that were on the rows deleted at the start moved to the rows after them, and are told)
    expect(kept(out.warnings).filter((l) => !/part xl\/charts\/chart1\.xml/.test(l))).toEqual([
      `${KEPT_ANCHOR_ID}: sheet "Grid", picture "Red square" B9: ${MOVED}.`,
      `${KEPT_ANCHOR_ID}: sheet "Grid", picture "Hostile SVG" G9: ${MOVED}.`,
    ]);
    // a deleted column: the right corner of the text box moves to the column before it
    sheet.deleteCols(10, 1);
    expect([at(sheet, 'Note box').to?.col]).toEqual([9]);
  });

  it('when every row it covered is deleted an object that keeps its size is at the first row after them, at its size, and the export tells it; one that follows its cells stays where the file had it, and is told', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    sheet.deleteRows(8, 4);
    // "Cropped photo" (D9:F12, oneCell) moves to the row that takes the place of the deleted ones (row 9 of the file is now row 8), as tall as the file made it: 571,500 EMU is three rows of 20 px less nothing
    const photo = at(sheet, 'Cropped photo');
    expect(photo.stays).toBeUndefined();
    expect(photo.moved).toBe('deleted');
    expect([photo.from?.row, photo.to?.row]).toEqual([8, 11]);
    // "Metafile" (I9:K12, twoCell) has nothing left to follow: it stays where the file had it
    const metafile = at(sheet, 'Metafile');
    expect(metafile.stays).toBe('deleted');
    expect([metafile.from?.row, metafile.to?.row]).toEqual([8, 11]);
    const out = await save(wb);
    const lines = kept(out.warnings);
    expect(lines).toEqual(expect.arrayContaining([`${KEPT_ANCHOR_ID}: sheet "Grid", picture "Cropped photo" D9:F12: ${MOVED}.`, `${KEPT_ANCHOR_ID}: sheet "Grid", picture "Metafile" I9:K12: the rows or columns the range covered were all deleted, so it stays where the file had it.`]));
    expect(lines.some((l) => /picture "Red square" B9: the rows or columns the range/.test(l))).toBe(false);
    expect(corners(out.drawing)['Cropped photo']).toEqual([[3, 8], [5, 11]]);
    expect(corners(out.drawing)['Metafile']).toEqual([[8, 8], [10, 11]]);
    // the chart is below: it moved up four rows
    expect(corners(out.drawing)['Sales chart']).toEqual([[1, 9], [6, 21]]);
    // and what is inserted at the place of the deleted rows moves it later: two rows above it, and it is two rows down at the same size
    sheet.insertRows(0, 2);
    const later = at(sheet, 'Cropped photo');
    expect([later.from?.row, later.to?.row]).toEqual([10, 13]);
    expect(corners((await save(wb)).drawing)['Cropped photo']).toEqual([[3, 10], [5, 13]]);
  });

  describe('a hidden row, a height and a width: each object does what its editAs says (ECMA-376 ST_EditAs)', () => {
    const anchorOf = (text: string, name: string): string => new RegExp(`<xdr:(one|two)CellAnchor[^>]*>(?:(?!</xdr:(?:one|two)CellAnchor>)[\\s\\S])*name="${name}"[\\s\\S]*?</xdr:(?:one|two)CellAnchor>`).exec(text)![0];
    /** Every anchor of the drawing that is not named is the file's, byte for byte. */
    const othersAsWritten = async (drawing: string, moved: string[]): Promise<void> => {
      const base = await original('grid-objects.xlsx');
      for (const name of Object.keys(corners(base))) if (!moved.includes(name) && name !== 'Corner GIF') expect(anchorOf(drawing, name)).toBe(anchorOf(base, name));
    };

    it('a hidden row inside the objects: every one stays attached and nothing is told; one that keeps its size covers the next row that shows', async () => {
      const { wb, sheet } = await opened('grid-objects.xlsx');
      sheet.hideRow(10);
      expect(sheet.getResolvedObjects().map((r) => r.stays)).toEqual(new Array(8).fill(undefined));
      // "Cropped photo" (oneCell) keeps its three rows that show: rows 9, 10 and 12 (row 11 is hidden), so it ends at the top of row 13
      expect(at(sheet, 'Cropped photo')).toMatchObject({ from: { row: 8, col: 3 }, to: { row: 12, col: 5, rowOff: 0 } });
      // "Metafile" (twoCell) is at the same cells, a row shorter to look at
      expect(at(sheet, 'Metafile')).toMatchObject({ from: { row: 8 }, to: { row: 11 } });
      // "Callout" (absolute) is where it was on the screen: with a row above it hidden, the cells at that distance are a row further down
      expect(at(sheet, 'Callout')).toMatchObject({ from: { row: 14, col: 7 }, to: { row: 17, col: 9 } });
      const out = await save(wb);
      expect(corners(out.drawing)['Cropped photo']).toEqual([[3, 8], [5, 12]]);
      expect(corners(out.drawing)['Callout']).toEqual([[7, 14], [9, 17]]);
      await othersAsWritten(out.drawing, ['Cropped photo', 'Callout']);
      expect(kept(out.warnings).filter((l) => !/part xl\/charts\/chart1\.xml/.test(l))).toEqual([]);
    });

    it('a row made taller inside them: twoCell is at the same cells, oneCell keeps its size, absolute is at its distance, so the rows above it that grew move it up', async () => {
      const { wb, sheet } = await opened('grid-objects.xlsx');
      // row 10 (index 9) is 60 px, 40 px more than the 20 px it was: inside "Cropped photo" (oneCell) and "Metafile" (twoCell), and above "Callout" (absolute) and everything below
      sheet.setRowHeight(9, 60);
      expect(sheet.getResolvedObjects().map((r) => r.stays)).toEqual(new Array(8).fill(undefined));
      // oneCell: its 60 px (three rows of 20) are one row of 20 and 40 px of the next
      expect(at(sheet, 'Cropped photo')).toMatchObject({ from: { row: 8, col: 3, rowOff: 0 }, to: { row: 9, col: 5, rowOff: 381_000, colOff: 0 } });
      expect(at(sheet, 'Metafile')).toMatchObject({ from: { row: 8 }, to: { row: 11 } });
      // absolute: the same distance from the top, and 40 px more rows above it: two rows nearer the top
      expect(at(sheet, 'Callout')).toMatchObject({ from: { row: 11, col: 7, rowOff: 0 }, to: { row: 14, col: 9, rowOff: 0 } });
      const out = await save(wb);
      expect(corners(out.drawing)['Cropped photo']).toEqual([[3, 8], [5, 9]]);
      expect(corners(out.drawing)['Callout']).toEqual([[7, 11], [9, 14]]);
      expect(corners(out.drawing)['Metafile']).toEqual(corners(await original('grid-objects.xlsx'))['Metafile']);
      await othersAsWritten(out.drawing, ['Cropped photo', 'Callout']);
      expect(kept(out.warnings).filter((l) => !/part xl\/charts\/chart1\.xml/.test(l))).toEqual([]);
    });

    it('a column made wider inside them, in the same way', async () => {
      const { wb, sheet } = await opened('grid-objects.xlsx');
      // column E (index 4) is 200 px, 100 px more: inside "Cropped photo" (columns D to F) and the chart, before "Callout" (column H on)
      sheet.setColWidth(4, 200);
      expect(at(sheet, 'Cropped photo')).toMatchObject({ from: { col: 3, colOff: 0 }, to: { col: 4, colOff: 952_500, row: 11 } });
      expect(at(sheet, 'Sales chart')).toMatchObject({ from: { col: 1 }, to: { col: 6 } });
      expect(at(sheet, 'Callout')).toMatchObject({ from: { col: 6, colOff: 0, row: 13 }, to: { col: 8, colOff: 0, row: 16 } });
      const out = await save(wb);
      expect(corners(out.drawing)['Cropped photo']).toEqual([[3, 8], [4, 11]]);
      expect(corners(out.drawing)['Callout']).toEqual([[6, 13], [8, 16]]);
      await othersAsWritten(out.drawing, ['Cropped photo', 'Callout']);
    });

    it('a hidden column inside them: oneCell keeps its size over the columns that show, absolute is where it was on the screen (a column to the right), twoCell is at the same cells', async () => {
      const { wb, sheet } = await opened('grid-objects.xlsx');
      // column E (index 4) is inside "Cropped photo" (columns D to F) and the chart (B to G), before "Callout" (H to J)
      sheet.hideCol(4);
      expect(sheet.getResolvedObjects().map((r) => r.stays)).toEqual(new Array(8).fill(undefined));
      // the picture's two columns (200 px) are column D and the one after the hidden E: it ends at the left of column G
      expect(at(sheet, 'Cropped photo')).toMatchObject({ from: { col: 3, colOff: 0 }, to: { col: 6, colOff: 0, row: 11 } });
      expect(at(sheet, 'Sales chart')).toMatchObject({ from: { col: 1 }, to: { col: 6 } });
      expect(at(sheet, 'Callout')).toMatchObject({ from: { col: 8, colOff: 0, row: 13 }, to: { col: 10, colOff: 0, row: 16 } });
      const out = await save(wb);
      expect(corners(out.drawing)['Cropped photo']).toEqual([[3, 8], [6, 11]]);
      expect(corners(out.drawing)['Callout']).toEqual([[8, 13], [10, 16]]);
      await othersAsWritten(out.drawing, ['Cropped photo', 'Callout']);
    });

    it('a resize below and after every object, and a resize of what is not covered, change nothing: the drawing is written byte for byte', async () => {
      const { wb, sheet } = await opened('grid-objects.xlsx');
      sheet.setRowHeight(60, 50);
      sheet.setColWidth(30, 10);
      sheet.hideRow(70);
      const out = await save(wb);
      expect(out.drawing).toBe(await original('grid-objects.xlsx'));
      expect(kept(out.warnings)).toEqual([]);
    });

    it('a resize and back is nothing written: the corners come back to the file’s', async () => {
      const { wb, sheet } = await opened('grid-objects.xlsx');
      sheet.setRowHeight(9, 60);
      sheet.setRowHeight(9, 20);
      expect((await save(wb)).drawing).toBe(await original('grid-objects.xlsx'));
    });
  });

  it('follows an undo and a redo of an insert: where an object is comes from the order of the rows, nothing is written', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const base = corners(await original('grid-objects.xlsx'));
    wb.recordHistory();
    sheet.insertRows(0, 3);
    expect(corners((await save(wb)).drawing)['Red square']).toEqual([[1, 11]]);
    expect(wb.undo()).toBe(true);
    const back = await save(wb);
    expect(corners(back.drawing)).toEqual(base);
    expect(back.drawing).toBe(await original('grid-objects.xlsx'));
    expect(at(wb.getSheet() as SheetImpl, 'Red square').from?.row).toBe(8);
    expect(wb.redo()).toBe(true);
    expect(corners((await save(wb)).drawing)['Red square']).toEqual([[1, 11]]);
  });

  it('keeps the objects where their places are when the rows under them are sorted', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    // a picture over the data rows that the sort moves (rows 1 to 5 hold Region, Q1, Q2, Q3)
    const first = sheet.getObjects()[0];
    const row1 = sheet.ensureRowId(1);
    const row3 = sheet.ensureRowId(3);
    const col = sheet.ensureColId(1);
    const placed: SheetObject = { ...first, anchor: { type: 'twoCell', from: { rowId: row1, colId: col, rowOff: 0, colOff: 0, row: 1, col: 1 }, to: { rowId: row3, colId: col, rowOff: 0, colOff: 0, row: 3, col: 2 } }, spans: first.spans };
    sheet.setObjects([placed, ...sheet.getObjects().slice(1)]);
    wb.setSortOrder([{ column: 1, direction: 'desc' }]);
    const idsBefore = [sheet.getRowId(1), sheet.getRowId(2), sheet.getRowId(3)];
    wb.sortSheet();
    // the sort moved the ids of the rows, so the rows that were there are elsewhere ...
    expect([sheet.getRowId(1), sheet.getRowId(2), sheet.getRowId(3)]).not.toEqual(idsBefore);
    // ... and the picture is at rows 1 to 3 still
    const r = sheet.getResolvedObjects()[0];
    expect([r.from?.row, r.to?.row]).toEqual([1, 3]);
    expect(r.stays).toBeUndefined();
    // a sort that moves no corner leaves the objects as they were
    const list = sheet.getObjects();
    wb.sortSheet();
    expect(sheet.getObjects().length).toBe(list.length);
  });
});

describe('what is written is read back as the same objects', () => {
  it('imports the exported file to the same objects at the same cells, after edits', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    sheet.insertRows(2, 3);
    sheet.deleteCols(0, 1);
    const bytes = await exportToXlsx(wb);
    const again = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, again);
    const dump = (s: SheetImpl): unknown => s.getResolvedObjects().map((r) => [r.object.kind, r.object.name, r.object.image?.shown, r.from && [r.from.row, r.from.col], r.to && [r.to.row, r.to.col]]);
    expect(dump(again.getSheet() as SheetImpl)).toEqual(dump(sheet));
  });

  it('writes every kept part the objects name, with their relationships, so the file keeps the pictures and the chart', async () => {
    const { wb } = await opened('grid-objects.xlsx');
    const out = await save(wb);
    for (const part of ['xl/media/image1.png', 'xl/media/image2.jpg', 'xl/media/image3.svg', 'xl/media/image4.emf', 'xl/media/image5.gif', 'xl/charts/chart1.xml', 'xl/drawings/_rels/drawing1.xml.rels']) expect(out.zip.file(part)).not.toBeNull();
    const media = await out.zip.file('xl/media/image1.png')!.async('uint8array');
    const source = await (await JSZip.loadAsync(load('grid-objects.xlsx'))).file('xl/media/image1.png')!.async('uint8array');
    expect([...media]).toEqual([...source]);
  });
});

describe('what the import cuts is told', () => {
  it('models no more objects than maxObjects, keeps the drawing whole, and reports the rest (xlsx.package.sizeLimit) and counts it as anchors that stay', async () => {
    const { wb, sheet, loss } = await opened('grid-objects.xlsx', { limits: { maxObjects: 3 } });
    expect(sheet.getObjects()).toHaveLength(3);
    expect(sheet.config.objectsRest).toBe(5);
    const cut = loss.items.find((i) => i.id === 'xlsx.package.sizeLimit' && /drawing object/.test(i.label));
    expect(cut).toMatchObject({ count: 5, state: 'kept', where: ['sheet "Grid"'] });
    expect(loss.items.find((i) => i.id === KEPT_ANCHOR_ID)).toMatchObject({ count: 5 });
    sheet.insertRows(0, 1);
    const out = await save(wb);
    expect(kept(out.warnings)).toEqual([expect.stringMatching(/drawing objects that are not modelled/)]);
    // the three are where their cells are, the five others where the file had them
    const base = corners(await original('grid-objects.xlsx'));
    const moved = corners(out.drawing);
    const order = Object.keys(base);
    expect(order.slice(0, 3).map((n) => moved[n][0][1])).toEqual(order.slice(0, 3).map((n) => base[n][0][1] + 1));
    expect(Object.fromEntries(order.slice(3).map((n) => [n, moved[n]]))).toEqual(Object.fromEntries(order.slice(3).map((n) => [n, base[n]])));
  });

  it('draws no picture past maxImages and reports it (xlsx.package.sizeLimit); it is kept and shown as a placeholder', async () => {
    const { sheet, loss } = await opened('grid-objects.xlsx', { limits: { maxImages: 2 } });
    expect(sheet.getObjects().filter((o) => o.image?.shown).length).toBe(2);
    expect(sheet.getObjects().filter((o) => o.image?.why === 'count').length).toBe(2);
    expect(loss.items.find((i) => i.id === 'xlsx.package.sizeLimit' && /picture/.test(i.label))).toMatchObject({ count: 2, state: 'kept' });
  });
});

describe('open, export, open again: every fixture keeps its objects', () => {
  const roots = [FIXTURES, path.resolve(__dirname, '../../../../e2e/fixtures')];
  const files = roots.flatMap((root) => fs.readdirSync(root).filter((f) => /\.xlsx$/.test(f) && !/^edge-/.test(f)).map((f) => path.join(root, f)));

  it.each(files.map((f) => [path.relative(path.resolve(__dirname, '../../../..'), f), f] as const))('%s', async (_name, file) => {
    const dump = (wb: WorkbookImpl): unknown =>
      wb.getData().sheets.map((s) => {
        const sheet = wb.getSheet(s.id) as SheetImpl;
        return sheet.getResolvedObjects().map((r) => [r.object.kind, r.object.name, r.object.alt, r.object.image?.shown, r.from && [r.from.row, r.from.col, r.from.rowOff, r.from.colOff], r.to && [r.to.row, r.to.col, r.to.rowOff, r.to.colOff], r.object.anchor.pos, r.stays ?? null]);
      });
    const a = new WorkbookImpl('a', 'A');
    await importFromXlsx(new Uint8Array(fs.readFileSync(file)), a);
    const b = new WorkbookImpl('b', 'B');
    await importFromXlsx(await exportToXlsx(a), b);
    expect(dump(b)).toEqual(dump(a));
    // and the second write is the same drawing as the first
    const first = await JSZip.loadAsync(await exportToXlsx(a));
    const second = await JSZip.loadAsync(await exportToXlsx(b));
    const drawings = Object.keys(first.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n));
    expect(Object.keys(second.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n))).toEqual(drawings);
    for (const n of drawings) expect(await second.file(n)!.async('string')).toBe(await first.file(n)!.async('string'));
  });
});

describe('anchoring the objects of a reader’s result', () => {
  async function again(mutate: (sheet: NonNullable<Awaited<ReturnType<typeof importXlsx>>['sheets'][number]['opaque']>, result: Awaited<ReturnType<typeof importXlsx>>) => void): Promise<SheetImpl> {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const result = await importXlsx(load('grid-objects.xlsx'));
    mutate(result.sheets[0].opaque!, result);
    anchorSheets(wb, [sheet.id], result);
    return wb.getSheet() as SheetImpl;
  }

  it('keeps only the anchors of the drawing when the reader found none that are objects, and nothing when it found no anchors either', async () => {
    const onlyRest = await again((o) => {
      o.objects = [];
      o.objectsRest = 4;
    });
    expect(onlyRest.getObjects()).toEqual([]);
    expect(onlyRest.config.objectsRest).toBe(4);
    const nothing = await again((o) => {
      o.objects = [];
      delete o.objectsRest;
    });
    // (no objects and no anchors: what the sheet had is left as it was)
    expect(nothing.getObjects()).toHaveLength(8);
    // objects and a reader that gave no count (not 0): none is recorded, as before; with the count given, 0 is
    const unsaid = await again((o) => {
      delete o.objectsRest;
    });
    expect(unsaid.getObjects()).toHaveLength(8);
    expect(unsaid.config.objectsRest).toBeUndefined();
    const said = await again((o) => {
      o.objectsRest = 0;
    });
    expect(said.config.objectsRest).toBe(0);
  });

  it('does not model an object whose anchor corners are not where the reader said in the text the editor reads (it stays, counted), nor any when the drawing is not in the result', async () => {
    const shifted = await again((o) => {
      (o.objects as NonNullable<typeof o.objects>)[0].spans.from!.start += 3;
      o.objectsRest = 2;
    });
    expect(shifted.getObjects()).toHaveLength(7);
    expect(shifted.getObjects()[0].name).toBe('Cropped photo');
    expect(shifted.config.objectsRest).toBe(3);
    const missing = await again((_o, result) => {
      result.opaqueParts = [];
    });
    expect(missing.getObjects()).toEqual([]);
    expect(missing.config.objectsRest).toBe(8);
    // (a result with no bytes at all, a drawing the graph does not name)
    const none = await again((_o, result) => {
      delete result.opaqueParts;
    });
    expect(none.config.objectsRest).toBe(8);
    const unnamed = await again((o) => {
      for (const object of o.objects ?? []) object.drawing = 'xl/drawings/other.xml';
    });
    expect(unnamed.config.objectsRest).toBe(8);
    // (a workbook that keeps no graph)
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const result = await importXlsx(load('grid-objects.xlsx'));
    wb.opaque = undefined;
    anchorSheets(wb, [sheet.id], result);
    expect((wb.getSheet() as SheetImpl).config.objectsRest).toBe(8);
  });
});

describe('a drawing with no anchors in it (read, and nothing left over)', () => {
  const emptied = async (): Promise<Uint8Array> => {
    const zip = await JSZip.loadAsync(load('grid-objects.xlsx'));
    const text = await zip.file('xl/drawings/drawing1.xml')!.async('string');
    zip.file('xl/drawings/drawing1.xml', text.slice(0, text.indexOf('>', text.indexOf('<xdr:wsDr')) + 1) + '</xdr:wsDr>');
    return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
  };

  it('is not told as an anchor that stays: no keptAnchor on import, and none, nor a "not modelled" line, after an insert and an export', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const { loss } = await importFromXlsx(await emptied(), wb);
    const sheet = wb.getSheet() as SheetImpl;
    expect(loss.items.map((i) => i.id)).not.toContain(KEPT_ANCHOR_ID);
    expect(sheet.getObjects()).toEqual([]);
    expect(sheet.config.objectsRest).toBe(0);
    wb.recordHistory();
    sheet.insertRows(0, 2);
    const out = await save(wb);
    expect(kept(out.warnings).filter((l) => /drawing/.test(l))).toEqual([]);
    expect(out.warnings.some((m) => /not modelled/.test(m))).toBe(false);
    expect(wb.getPreservedContent().sheets.every((s) => !s.keptInPlace)).toBe(true);
  });

  it('is still told when it was never read (a document saved before objects were read says neither): the whole drawing stays', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(await emptied(), wb);
    const sheet = wb.getSheet() as SheetImpl;
    sheet.config.objectsRest = undefined;
    wb.recordHistory();
    sheet.insertRows(0, 2);
    const out = await save(wb);
    expect(out.warnings.some((m) => /drawing objects that are not modelled/.test(m))).toBe(true);
  });
});

describe('an anchor that cannot be written again stays, and the export says so', () => {
  it('tells an object whose drawing is not in the workbook, and one whose corner is not where its place says in the text, and writes nothing for either', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const [first, second, ...others] = sheet.getObjects();
    const spans = second.spans.from as { start: number; end: number; tag: string };
    sheet.setObjects([{ ...first, drawing: 'xl/drawings/not-there.xml' }, { ...second, spans: { ...second.spans, from: { ...spans, start: spans.start + 2 } } }, ...others]);
    wb.recordHistory();
    sheet.insertRows(0, 1);
    const out = await save(wb);
    const lines = kept(out.warnings).filter((l) => !/part xl\/charts/.test(l));
    expect(lines).toEqual(expect.arrayContaining([
      `${KEPT_ANCHOR_ID}: sheet "Grid", picture "Red square" B9: its anchors are inside a drawing or a legacy drawing the editor does not read or cannot write again, and stay where the file had them.`,
      `${KEPT_ANCHOR_ID}: sheet "Grid", picture "Cropped photo" D9:F12: its anchors are inside a drawing or a legacy drawing the editor does not read or cannot write again, and stay where the file had them.`,
    ]));
    const base = corners(await original('grid-objects.xlsx'));
    expect(corners(out.drawing)['Red square']).toEqual(base['Red square']);
    expect(corners(out.drawing)['Cropped photo']).toEqual(base['Cropped photo']);
    // the others moved
    expect(corners(out.drawing)['Sales chart'][0][1]).toBe(base['Sales chart'][0][1] + 1);
  });

  it('tells an object once that stays (every row it covered was deleted) and is also the one a span was pointed at, and the object that pointed at it, and writes neither', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    const base = corners(await original('grid-objects.xlsx'));
    const [[, top], [, bottom]] = base['Note box'];
    const objects = sheet.getObjects();
    const note = objects.find((o) => o.name === 'Note box') as SheetObject;
    // (the chart's from span is the Note box's: a peer's value, well formed otherwise)
    sheet.setObjects(objects.map((o) => (o.name === 'Sales chart' ? { ...o, spans: { ...o.spans, from: note.spans.from } } : o)));
    wb.recordHistory();
    sheet.deleteRows(top, bottom - top + 1);
    const out = await save(wb);
    const lines = kept(out.warnings).filter((l) => !/part xl\/charts/.test(l));
    expect(lines.filter((l) => l.includes('text box "Note box"'))).toHaveLength(1);
    expect(lines.filter((l) => l.includes('chart "Sales chart"'))).toHaveLength(1);
    expect(corners(out.drawing)['Note box']).toEqual(base['Note box']);
    expect(corners(out.drawing)['Sales chart']).toEqual(base['Sales chart']);
  });
});

describe('grid-svg-budget.xlsx: an SVG over the paint budget and the objects the file hides are told on import and on export, and the drawing is saved unchanged (S16 review 8)', () => {
  const BUDGET_ID = 'xlsx.images.svgOverBudget';
  const HIDDEN_ID = 'xlsx.objects.hidden';
  const line = (warnings: string[], id: string): string[] => warnings.filter((m) => m.startsWith(`${id}:`));

  it('tells on import: the heavy part once as xlsx.images.svgOverBudget, and each hidden picture, chart and shape in the item of its kind', async () => {
    const { loss, sheet } = await opened('grid-svg-budget.xlsx');
    const item = (id: string) => loss.items.find((i) => i.id === id);
    expect(item(BUDGET_ID)).toMatchObject({ count: 1, state: 'kept', where: ['Budget'] });
    expect(item('xlsx.images')?.effect).toContain('Hidden in this file: 1 (kept, hidden).');
    expect(item('xlsx.charts')?.effect).toContain('Hidden in this file: 1 (kept, hidden).');
    expect(sheet.getObjects().map((o) => [o.name, o.hidden === true])).toEqual([
      ['Plain logo', false],
      ['Heavy chart', false],
      ['Heavy chart, small', false],
      ['Hidden picture', true],
      ['Hidden chart', true],
      ['Hidden callout', true],
    ]);
  });

  it('tells on export, with stable ids and the sheet and the object: the heavy part once (not the small box that names it again), and one line for each kind of hidden object; nothing else is told', async () => {
    const { wb } = await opened('grid-svg-budget.xlsx');
    const out = await save(wb);
    expect(line(out.warnings, BUDGET_ID)).toEqual([`${BUDGET_ID}: sheet "Budget", picture "Heavy chart" at D9 (part xl/media/image2.svg, paint weight 164590) is an SVG over the paint budget at the extent the file gives it: it is kept, saved back as the file had it, and shown as a placeholder.`]);
    expect(line(out.warnings, HIDDEN_ID)).toEqual([
      `${HIDDEN_ID}: sheet "Budget", picture "Hidden picture" at G61 is hidden in the file (\`hidden\` on its properties): it is kept, hidden, and saved back as the file had it (Excel's behaviour is not verified).`,
      expect.stringMatching(/^xlsx\.objects\.hidden: sheet "Budget", chart "Hidden chart" at I61:K64 is hidden in the file/),
      expect.stringMatching(/^xlsx\.objects\.hidden: sheet "Budget", shape "Hidden callout" at M61:O64 is hidden in the file/),
    ]);
    expect(out.warnings.filter((m) => m.startsWith('xlsx.package.keptAnchor'))).toEqual([]);
    // the file is saved as it was: the drawing is the one the file had, and the hidden attribute is still there
    expect(out.drawing).toBe(await original('grid-svg-budget.xlsx'));
    expect(out.drawing.match(/hidden="1"/g)).toHaveLength(3);
  });

  it('names the sheet as the file has it when the export gives file names, and tells nothing for a part this peer does not hold yet', async () => {
    const { wb, sheet } = await opened('grid-svg-budget.xlsx');
    const renamed = objectNoteLines(wb, new Map([[sheet.id, 'As the file has it']]));
    expect(renamed.filter((m) => m.startsWith(BUDGET_ID))[0]).toContain('sheet "As the file has it"');
    expect(renamed.filter((m) => m.startsWith(HIDDEN_ID))).toHaveLength(3);
    // (a part that is not here: a peer sent the objects and not yet the part)
    wb.opaqueParts.clear();
    expect(objectNoteLines(wb).filter((m) => m.startsWith(BUDGET_ID))).toEqual([]);
    expect(objectNoteLines(wb).filter((m) => m.startsWith(HIDDEN_ID))).toHaveLength(3);
  });

  it('tells the payload of review 8 (one path of 99 KB of random segments, evenodd, a stroke of 40, round joins, 50% opacity: 7.1 s in a canvas of 1200 x 800) as an SVG over the paint budget on import and on export, once for its part, and saves the drawing unchanged', async () => {
    let seed = 7;
    const digit = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 10;
    let d = 'M1 1 L';
    while (d.length < 99_000) d += `${digit()} ${digit()} `;
    const zip = await JSZip.loadAsync(load('grid-svg-budget.xlsx'));
    zip.file('xl/media/image2.svg', `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 1000"><path fill="#369" fill-rule="evenodd" stroke="#000" stroke-width="40" stroke-linejoin="round" opacity=".5" d="${d}"/></svg>`);
    const wb = new WorkbookImpl('wb', 'WB');
    const { loss } = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), wb);
    // (the part is named by two objects, the heavy box and a small one: one item, and one line)
    expect(loss.items.find((i) => i.id === BUDGET_ID)).toMatchObject({ count: 1, state: 'kept', where: ['Budget'] });
    const out = await save(wb);
    expect(line(out.warnings, BUDGET_ID)).toEqual([expect.stringMatching(/^xlsx\.images\.svgOverBudget: sheet "Budget", picture "Heavy chart" at D9 \(part xl\/media\/image2\.svg, paint weight \d+\) is an SVG over the paint budget at the extent the file gives it: it is kept, saved back as the file had it, and shown as a placeholder\.$/)]);
    expect(out.drawing).toBe(await original('grid-svg-budget.xlsx'));
  });

  it('tells a hidden text box on export as it does a picture, a chart and a shape (the line is for any kind of object): the id, the sheet and the object, and nothing else for it', async () => {
    const { wb, sheet } = await opened('grid-objects.xlsx');
    expect(objectNoteLines(wb).filter((m) => m.startsWith(HIDDEN_ID))).toEqual([]);
    sheet.setObjects(sheet.getObjects().map((o) => (o.name === 'Note box' ? { ...o, hidden: true } : o)));
    const lines = objectNoteLines(wb);
    expect(lines).toEqual([expect.stringMatching(/^xlsx\.objects\.hidden: sheet "Grid", text box "Note box" at [A-Z]+\d+:[A-Z]+\d+ is hidden in the file \(`hidden` on its properties\): it is kept, hidden, and saved back as the file had it/)]);
  });

  it('gives the first 20 lines of each kind and counts the rest: 25 hidden objects and 22 distinct heavy SVG parts', async () => {
    const zip = await JSZip.loadAsync(load('grid-svg-budget.xlsx'));
    let drawing = await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
    let rels = await (zip.file('xl/drawings/_rels/drawing1.xml.rels') as JSZip.JSZipObject).async('string');
    const anchors = drawing.match(/<xdr:oneCellAnchor>.*?<\/xdr:oneCellAnchor>/g) as string[];
    const heavy = anchors[1];
    const hiddenPic = anchors[3];
    let extra = '';
    for (let i = 0; i < 22; i++) {
      const svg = await (zip.file('xl/media/image2.svg') as JSZip.JSZipObject).async('string');
      zip.file(`xl/media/heavy${i}.svg`, svg.replace('#c83c1e', `#${(0x100000 + i * 7).toString(16)}`));
      rels = rels.replace('</Relationships>', `<Relationship Id="rIdH${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/heavy${i}.svg"/></Relationships>`);
      extra += heavy.replace(/r:embed="[^"]*"/, `r:embed="rIdH${i}"`).replace(/cNvPr id="\d+" name="[^"]*" descr="[^"]*"/, `cNvPr id="${200 + i}" name="Heavy ${i}" descr="Heavy ${i}"`);
    }
    // (the first heavy part named by a second big object: told once)
    extra += heavy.replace(/cNvPr id="\d+" name="[^"]*" descr="[^"]*"/, 'cNvPr id="199" name="Heavy twice" descr="Heavy twice"');
    for (let i = 0; i < 24; i++) extra += hiddenPic.replace(/cNvPr hidden="1" id="\d+" name="[^"]*" descr="[^"]*"/, `cNvPr hidden="1" id="${300 + i}" name="Hidden ${i}" descr="Hidden ${i}"`);
    drawing = drawing.replace('</xdr:wsDr>', `${extra}</xdr:wsDr>`);
    zip.file('xl/drawings/drawing1.xml', drawing);
    zip.file('xl/drawings/_rels/drawing1.xml.rels', rels);
    const wb = new WorkbookImpl('wb', 'WB');
    await importFromXlsx(new Uint8Array(await zip.generateAsync({ type: 'uint8array' })), wb);
    const warnings: string[] = [];
    await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    // (the part of the first heavy picture and 22 more: 23 parts; the part used twice is told once)
    expect(line(warnings, BUDGET_ID)).toHaveLength(21);
    expect(line(warnings, BUDGET_ID)[20]).toBe(`${BUDGET_ID}: 3 more SVG parts over the paint budget are kept and shown as placeholders, in the same way.`);
    expect(line(warnings, HIDDEN_ID)).toHaveLength(21);
    expect(line(warnings, HIDDEN_ID)[20]).toBe(`${HIDDEN_ID}: 7 more objects the file hides are kept, hidden, in the same way.`);
  });

  it('says nothing for a workbook whose objects are shown, whose picture is not an SVG, or whose part this peer does not hold', async () => {
    const { wb } = await opened('grid-objects.xlsx');
    const warnings: string[] = [];
    await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(line(warnings, BUDGET_ID)).toEqual([]);
    expect(line(warnings, HIDDEN_ID)).toEqual([]);
    // a part that is not here (a peer sent the objects and not yet the part) is nothing to count
    const { wb: joined } = await opened('grid-svg-budget.xlsx');
    joined.opaqueParts.clear();
    const lines: string[] = [];
    await exportToXlsx(joined, { onWarning: (m) => lines.push(m) }).catch(() => undefined);
    expect(line(lines, BUDGET_ID)).toEqual([]);
  });
});

describe('grid-svg-gradient.xlsx: a gradient of three stops and a gradient for a stroke are over the paint budget, told on import and on export, and the drawing is saved unchanged', () => {
  const BUDGET_ID = 'xlsx.images.svgOverBudget';

  it('tells on import: the two parts that are over the budget as xlsx.images.svgOverBudget (a gradient fill of two stops and one with a plain stroke are drawn, not told)', async () => {
    const { loss, sheet } = await opened('grid-svg-gradient.xlsx');
    expect(loss.items.find((i) => i.id === BUDGET_ID)).toMatchObject({ count: 2, state: 'kept', where: ['Gradients'] });
    expect(sheet.getObjects().map((o) => o.name)).toEqual(['Gradient of two stops', 'Gradient of three stops', 'Gradient stroke', 'Gradient fill, plain stroke']);
  });

  it('tells on export, with the sheet, the object and the part, once for each of the two parts, and nothing for the two that are drawn; the drawing is the one the file had', async () => {
    const { wb } = await opened('grid-svg-gradient.xlsx');
    const out = await save(wb);
    const told = out.warnings.filter((m) => m.startsWith(`${BUDGET_ID}:`));
    expect(told).toHaveLength(2);
    expect(told[0]).toMatch(/^xlsx\.images\.svgOverBudget: sheet "Gradients", picture "Gradient of three stops" at E9 \(part xl\/media\/image2\.svg, paint weight 392\) is an SVG over the paint budget/);
    expect(told[1]).toMatch(/^xlsx\.images\.svgOverBudget: sheet "Gradients", picture "Gradient stroke" at H9 \(part xl\/media\/image3\.svg, paint weight 390\) is an SVG over the paint budget/);
    expect(out.drawing).toBe(await original('grid-svg-gradient.xlsx'));
  });
});
