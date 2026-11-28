import { test, expect, type Page } from '@playwright/test';
import ExcelJS from 'exceljs';
import { SheetsPage, HEADER_W, HEADER_H } from '../support/sheets';
import { collectAlerts, collectPageErrors, openViaChooser } from '../support/file-io';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

type Rgb = [number, number, number];
const RED: Rgb = [255, 0, 0];
const GREEN: Rgb = [0, 255, 0];
const BLUE: Rgb = [0, 0, 255];

/**
 * A workbook whose formatting is all in the default formats of columns and rows: column C (index 2) is red, row 6 (index 5) is green, column E
 * (index 4) has a thick blue right edge and row 9 (index 8) a thick blue bottom edge. The only cell with a value is A1, so every cell checked
 * below is empty and can only be drawn from the format of its column or row. Every formatted column and row has an explicit size (100 px wide,
 * 20 px tall: the width of an unformatted column and the height of an unformatted row in the editor), and the positions the spec reads are
 * taken from the sizes the model holds, so it does not depend on what the importer does with the sizes of columns and rows past the last cell.
 */
async function formattedColumnsAndRows(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  ws.getCell('A1').value = 'x';
  const solid = (argb: string): ExcelJS.Fill => ({
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb },
  });
  const blue = { argb: 'FF0000FF' };
  // 100 px: Excel's width in characters is (px - 5) / 7
  ws.getColumn(3).width = 95 / 7;
  ws.getColumn(5).width = 95 / 7;
  ws.getColumn(3).fill = solid('FFFF0000');
  ws.getColumn(5).border = { right: { style: 'thick', color: blue } };
  // 15 points is 20 px
  const row = ws.getRow(6);
  row.height = 15;
  row.fill = solid('FF00FF00');
  const edge = ws.getRow(9);
  edge.height = 15;
  edge.border = { bottom: { style: 'thick', color: blue } };
  return Buffer.from(await wb.xlsx.writeBuffer());
}

/** The pixels of the canvas in the CSS rectangle (x, y, w, h), as [r, g, b] triples, read back from the canvas itself. */
const pixels = (sheet: SheetsPage, x: number, y: number, w: number, h: number) =>
  sheet.canvas.evaluate(
    (canvas, [px, py, pw, ph]) => {
      const ratio = window.devicePixelRatio || 1;
      const ctx = (canvas as HTMLCanvasElement).getContext('2d')!;
      const data = ctx.getImageData(
        Math.round(px * ratio),
        Math.round(py * ratio),
        Math.max(1, Math.round(pw * ratio)),
        Math.max(1, Math.round(ph * ratio))
      ).data;
      const out: Array<[number, number, number]> = [];
      for (let i = 0; i < data.length; i += 4) out.push([data[i], data[i + 1], data[i + 2]]);
      return out;
    },
    [x, y, w, h] as const
  );

const near = (a: Rgb, b: Rgb) => a.every((v, i) => Math.abs(v - b[i]) <= 8);

/** The model's column widths and row heights (px) of the first 12 columns and 14 rows, as the canvas lays them out. */
const sizesOf = (page: Page) =>
  page.evaluate(() => {
    const sheet = (window as any).__spindle.workbook.getSheet(undefined);
    return {
      cols: Array.from({ length: 12 }, (_, c) => sheet.getColWidth(c) as number),
      rows: Array.from({ length: 14 }, (_, r) => sheet.getRowHeight(r) as number),
    };
  });

test.describe('sheets: the canvas draws the formats of columns and rows (pixels read back from the canvas)', () => {
  let sheet: SheetsPage;
  let pageErrors: string[];
  let alerts: string[];
  test.beforeEach(async ({ page }) => {
    pageErrors = collectPageErrors(page);
    alerts = collectAlerts(page);
    sheet = new SheetsPage(page);
    await sheet.goto();
    await openViaChooser(page, 'Open file (.xlsx, .csv)', {
      name: 'lines.xlsx',
      mimeType: XLSX_MIME,
      buffer: await formattedColumnsAndRows(),
    });
    // the file's column and row formats are in the model once the import has run (the canvas draws them on its next frame)
    await expect
      .poll(() =>
        page.evaluate(() => {
          const sheet = (window as any).__spindle.workbook.getSheet(undefined);
          return [sheet.getColFormat(2) !== undefined, sheet.getRowFormat(5) !== undefined];
        })
      )
      .toEqual([true, true]);
  });
  test.afterEach(() => {
    expect(pageErrors, 'uncaught page errors').toEqual([]);
    expect(alerts, 'unexpected alert dialogs').toEqual([]);
  });

  /** The left edge of a column and the top edge of a row, from the sizes in the model. */
  const edges = async (page: Page) => {
    const { cols, rows } = await sizesOf(page);
    const sum = (sizes: number[], n: number, origin: number) =>
      sizes.slice(0, n).reduce((a, b) => a + b, origin);
    return {
      left: (col: number) => sum(cols, col, HEADER_W),
      top: (row: number) => sum(rows, row, HEADER_H),
      cols,
      rows,
    };
  };

  /** The colour at the centre of a cell (a 3 x 3 patch, all of one colour: no text or line crosses it). */
  const centre = async (page: Page, row: number, col: number) => {
    const e = await edges(page);
    const x = e.left(col) + e.cols[col] / 2;
    const y = e.top(row) + e.rows[row] / 2;
    return pixels(sheet, x - 1, y - 1, 3, 3);
  };
  const expectFill = (page: Page, row: number, col: number, colour: Rgb) =>
    expect
      .poll(async () => (await centre(page, row, col)).every((p) => near(p, colour)))
      .toBe(true);

  test('S-FMT-20 an empty cell in a column with a fill draws the fill, and a neighbour without one does not', async ({
    page,
  }) => {
    await expectFill(page, 2, 2, RED);
    await expectFill(page, 12, 2, RED);
    // the neighbouring columns are the background, not the fill
    expect((await centre(page, 2, 1)).every((p) => !near(p, RED) && !near(p, GREEN))).toBe(true);
    expect((await centre(page, 2, 3)).every((p) => !near(p, RED) && !near(p, GREEN))).toBe(true);
  });

  test('S-FMT-21 an empty cell in a row with a fill draws the fill, and the row wins over the column where they cross', async ({
    page,
  }) => {
    await expectFill(page, 5, 0, GREEN);
    await expectFill(page, 5, 6, GREEN);
    // C6 is in the red column and the green row: the row's format is the cell's
    await expectFill(page, 5, 2, GREEN);
    expect((await centre(page, 4, 0)).every((p) => !near(p, GREEN) && !near(p, RED))).toBe(true);
  });

  test('S-FMT-22 a border on the edge of a column and of a row draws a line there', async ({
    page,
  }) => {
    // the right edge of column E is the left edge of column F; the bottom edge of row 9 is the top edge of row 10 (both from the model's sizes). A thick line is
    // centred on the edge and several pixels wide: some pixel of a strip across it is blue, and none of the strip's cells away from it is
    const e = await edges(page);
    const edgeX = e.left(5);
    const blueIn = async (x: number, y: number, w: number, h: number) =>
      (await pixels(sheet, x, y, w, h)).some((p) => near(p, BLUE));
    await expect.poll(() => blueIn(edgeX - 3, e.top(2) + 8, 6, 4)).toBe(true);
    expect(await blueIn(edgeX - 40, e.top(2) + 8, 6, 4)).toBe(false);
    const edgeY = e.top(9);
    await expect.poll(() => blueIn(e.left(7) + 40, edgeY - 3, 4, 6)).toBe(true);
    expect(await blueIn(e.left(7) + 40, edgeY - 12, 4, 6)).toBe(false);
  });
});
