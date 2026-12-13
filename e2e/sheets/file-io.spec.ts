import { readFile } from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import { test, expect, type Page } from '@playwright/test';
import { COL_W, HEADER_H, HEADER_W, ROW_H, SheetsPage } from '../support/sheets';
import {
  asUpload,
  captureDownload,
  collectAlerts,
  collectPageErrors,
  fixture,
  openViaChooser,
  type Downloaded,
} from '../support/file-io';
import { dumpWorkbook } from '../support/sheets-dump';
import { buildXlsx, readXlsx } from '../support/xlsx-package';
import { sniffImage, svgOverBudget } from '../../packages/shared/src/image-sniff';
import {
  MAX_PIE_SLICES,
  chartPaintOver,
  pieOver,
  renderChartImage,
  type ChartKind,
} from '../../packages/shared/src/chart';

const OPEN = 'Open file (.xlsx, .csv, .tsv)';
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function download(page: Page, label: RegExp): Promise<Downloaded> {
  await page.getByRole('button', { name: 'Download', exact: true }).click();
  return captureDownload(page, () => page.getByText(label).click());
}
const downloadXlsx = (page: Page) => download(page, /Microsoft Excel/);
const downloadCsv = (page: Page) => download(page, /^Comma-separated values/);

const loadXlsx = (bytes: Buffer) => readXlsx(bytes);

// The XLSX reader is a lazy import: on a loaded machine the first open of a test can take much longer than the default
// 7 s; every wait of the specs that open a file and then drive the tab strip waits on model or DOM state for up to 60 s (the wait
// for the import is bounded, never a fixed sleep). The test timeout below covers the hook too: `test.slow()` inside a test starts
// after `beforeEach` has loaded the page, so a starved box could time out in the hook before it applied.
const slowExpect = expect.configure({ timeout: 60_000 });

test.describe('sheets: file open / download round-trips', () => {
  test.describe.configure({ timeout: 120_000 });
  let sheet: SheetsPage;
  let pageErrors: string[];
  let alerts: string[];
  test.beforeEach(async ({ page }) => {
    pageErrors = collectPageErrors(page);
    alerts = collectAlerts(page);
    sheet = new SheetsPage(page);
    await sheet.goto();
  });
  test.afterEach(() => {
    expect(pageErrors, 'uncaught page errors').toEqual([]);
    expect(alerts, 'unexpected alert dialogs').toEqual([]);
  });

  // These fixtures contain things the importer drops (rich text in cells; non-comma delimiters),
  // so Open asks for confirmation first — see import-loss.spec.ts for the dialog itself.
  const LOSSY_FIXTURES = new Set(['styled-multisheet.xlsx', 'semicolon.csv', 'tabs.tsv.csv']);
  async function openFixture(page: Page, name: string) {
    await openViaChooser(page, OPEN, fixture(name));
    if (LOSSY_FIXTURES.has(name))
      await page.getByRole('button', { name: /^Import( anyway)?$/ }).click();
  }

  test('S-FIO-01 opening a LibreOffice .xlsx shows sheets, values, formulas, formats, merges and styles', async ({
    page,
  }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await expect(page.getByText('Costs', { exact: true })).toBeVisible();
    await expect(page.getByText('Notes ünï', { exact: true })).toBeVisible();
    await sheet.expectValue(0, 0, 'Item');

    const [sales, costs, notes] = await dumpWorkbook(page);
    expect([sales.name, costs.name, notes.name]).toEqual(['Sales', 'Costs', 'Notes ünï']);

    // values + formulas (calculated, not just cached)
    expect(sales.cells.B2.value).toBe(10);
    expect(sales.cells.D2).toMatchObject({ value: 25, formula: '=B2*C2' });
    expect(sales.cells.E3).toMatchObject({ value: 0.51, formula: '=D3/D$5' });
    expect(sales.cells.B5).toMatchObject({ value: 22, formula: '=SUM(B2:B4)' });
    expect(sales.cells.D5).toMatchObject({ value: 100, formula: '=SUM(D2:D4)' });
    // cross-sheet formulas
    expect(costs.cells.B1).toMatchObject({ value: 100, formula: '=Sales!D5' });
    expect(costs.cells.B2).toMatchObject({ value: 20, formula: '=Sales!D5*0.2' });
    expect(costs.cells.B3).toMatchObject({ value: 80, formula: '=B1-B2' });
    expect(notes.cells.A1.value).toBe('Café — naïve 日本語');

    // number formats: a code that maps exactly onto a structured type keeps it (percentage, date); the others are
    // stored verbatim as custom, so `$#,##0.00` (no quotes round the $) and `#,##0.0" kg"` survive a save unchanged
    expect(sales.cells.C2.format).toEqual({ type: 'custom', pattern: '$#,##0.00' });
    expect(sales.cells.E2.format).toMatchObject({ type: 'percentage', decimalPlaces: 1 });
    expect(sales.cells.F2).toMatchObject({
      value: 45366,
      format: { type: 'date', dateFormat: 'YYYY-MM-DD' },
    });
    expect(sales.cells.G2).toMatchObject({
      value: 1234.5,
      format: { type: 'custom', pattern: '#,##0.0" kg"' },
    });

    // styles: bold/fill/font colour/borders/alignment on the header, italic+fill on the banner, underline+colour
    expect(sales.cells.A1.style).toMatchObject({
      bold: true,
      fontColor: '#ffffff',
      backgroundColor: '#1f4e79',
      textAlign: 'center',
      borderTop: '1px solid #000000',
      borderLeft: '1px solid #000000',
    });
    expect(sales.cells.A5.style).toMatchObject({ bold: true });
    expect(sales.cells.D5.style).toMatchObject({ borderTop: '1px solid #000000' });
    expect(sales.cells.A7.style).toMatchObject({
      italic: true,
      backgroundColor: '#ffe699',
      textAlign: 'center',
    });
    expect(sales.cells.A9.style).toMatchObject({
      fontColor: '#c00000',
      textDecoration: 'underline',
    });
    expect(sales.cells.C9.style).toMatchObject({ textAlign: 'right' });

    // merged A7:D8
    expect(sales.merges).toEqual([[6, 0, 7, 3]]);
    // column widths follow the file (A is wider than B)
    expect(sales.colWidths[0]).toBeGreaterThan(sales.colWidths[1]);
    expect(sales.colWidths[0]).toBeGreaterThan(130);
  });

  test('S-FIO-02 sheet tabs switch between imported sheets', async ({ page }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await page.getByText('Costs', { exact: true }).click();
    await sheet.expectValue(0, 1, 100);
    await sheet.expectValue(2, 1, 80);
    await expect.poll(() => sheet.cellFormula(0, 1)).toBe('=Sales!D5');
    await page.getByText('Sales', { exact: true }).click();
    await sheet.expectValue(0, 0, 'Item');
  });

  test('S-FIO-03 opening a generated .xlsx restores frozen panes and column widths', async ({
    page,
  }) => {
    await openFixture(page, 'generated-frozen.xlsx');
    await sheet.expectValue(0, 0, 'Frozen header');
    const [frozen] = await dumpWorkbook(page, 4, 4);
    expect(frozen.name).toBe('Frozen');
    expect(frozen.frozen).toEqual({ rows: 2, cols: 1 });
    expect(frozen.colWidths[0]).toBeGreaterThan(frozen.colWidths[1]);
    // the file's saved result (4.5: this fixture's cached value is not B3 + C3) is what opens; it is not recalculated on load
    expect(frozen.cells.D3).toMatchObject({ value: 4.5, formula: '=SUM(B3:C3)' });
    expect(frozen.cells.A1.style).toMatchObject({ bold: true });
  });

  test('S-FIO-04 XLSX -> XLSX: the downloaded file keeps sheets, formulas, formats, merges and styles @smoke', async ({
    page,
  }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await sheet.expectValue(0, 0, 'Item');
    const original = await dumpWorkbook(page);

    const file = await downloadXlsx(page);
    expect(file.fileName).toMatch(/\.xlsx$/);
    const wb = await loadXlsx(file.bytes);
    expect(wb.sheetNames).toEqual(['Sales', 'Costs', 'Notes ünï']);

    const ws = wb.sheet('Sales');
    expect(ws.cell('B2').value).toBe(10);
    expect(ws.cell('D2')).toMatchObject({ formula: 'B2*C2' });
    expect(ws.cell('E2')).toMatchObject({ formula: 'D2/D$5' });
    expect(ws.cell('D5')).toMatchObject({ formula: 'SUM(D2:D4)', result: 100 });
    expect(wb.sheet('Costs').cell('B1')).toMatchObject({
      formula: 'Sales!D5',
      result: 100,
    });
    expect(wb.sheet('Notes ünï').cell('A1').value).toBe('Café — naïve 日本語');

    expect(ws.cell('C2').numFmt).toMatch(/\$.*#,##0\.00/);
    expect(ws.cell('E2').numFmt).toBe('0.0%');
    expect(ws.cell('F2').numFmt).toMatch(/yyyy.?-?mm.?-?dd/i);
    expect(ws.cell('G2').numFmt).toMatch(/#,##0\.0/);

    expect(ws.cell('A1').bold).toBe(true);
    expect(ws.cell('A1').fontColor).toMatch(/ffffff$/);
    expect(ws.cell('A1').fillColor).toMatch(/1f4e79$/);
    expect(ws.cell('A1').horizontal).toBe('center');
    expect(ws.cell('A1').borderTop).toBe('thin');
    expect(ws.cell('A7').italic).toBe(true);
    expect(ws.cell('A9').underline).toBeTruthy();
    expect(ws.cell('A9').fontColor).toMatch(/c00000$/);
    expect(ws.cell('C9').horizontal).toBe('right');
    expect(ws.merges).toEqual(['A7:D8']);
    expect(ws.colWidth(1) ?? 0).toBeGreaterThan(ws.colWidth(2) ?? 0);

    // Re-open the downloaded file through the UI: the model must match the first open. Opening is asynchronous and the
    // model still holds the first open until it finishes, so a poll on equality alone would pass on the stale model.
    // Replace the model with a different file first, then wait for the re-open to land (cell A1 changes back to
    // 'Item') before comparing.
    await openFixture(page, 'generated-frozen.xlsx');
    await sheet.expectValue(0, 0, 'Frozen header');
    expect(JSON.stringify(await dumpWorkbook(page))).not.toBe(JSON.stringify(original));
    await openViaChooser(page, OPEN, asUpload(file, XLSX_MIME));
    await sheet.expectValue(0, 0, 'Item');
    expect(await dumpWorkbook(page)).toEqual(original);
  });

  test('S-FIO-29 XLSX -> XLSX: a workbook with notes and a threaded comment is written with a threaded comments part and opens again with the same threads', async ({
    page,
  }) => {
    await openViaChooser(
      page,
      OPEN,
      path.resolve(__dirname, '..', '..', 'fixtures', 'xlsx', 'comments.xlsx')
    );
    await expect.poll(async () => (await dumpWorkbook(page))[0]?.threads.length).toBeGreaterThan(2);
    const original = await dumpWorkbook(page);
    // the thread with a reply is one thread of two comments
    expect(original[0].threads.some((t) => t.comments.length === 2)).toBe(true);

    const file = await downloadXlsx(page);
    // the file holds the thread as a threaded comment (with its person and its placeholder note), not a note with the thread in its text
    const zip = await JSZip.loadAsync(file.bytes);
    const parts = Object.keys(zip.files);
    expect(parts).toEqual(
      expect.arrayContaining([
        'xl/threadedComments/threadedComment1.xml',
        'xl/persons/person.xml',
        'xl/comments1.xml',
      ])
    );
    expect(await zip.file('xl/threadedComments/threadedComment1.xml')!.async('string')).toMatch(
      /parentId="\{[0-9A-F-]{36}\}"/
    );
    expect(await zip.file('docProps/app.xml')!.async('string')).toContain(
      '<Application>Spindle</Application>'
    );

    // Replace the model with a different file first, then wait for the re-open to land (the first sheet's name changes back) before comparing.
    await openFixture(page, 'generated-frozen.xlsx');
    await expect.poll(async () => (await dumpWorkbook(page))[0]?.name).toBe('Frozen');
    await openViaChooser(page, OPEN, asUpload(file, XLSX_MIME));
    await expect.poll(async () => (await dumpWorkbook(page))[0]?.name).toBe(original[0].name);
    expect(await dumpWorkbook(page)).toEqual(original);
  });

  test('S-FIO-05 XLSX -> XLSX keeps frozen panes and widths', async ({ page }) => {
    await openFixture(page, 'generated-frozen.xlsx');
    await sheet.expectValue(0, 0, 'Frozen header');
    const file = await downloadXlsx(page);
    const ws = (await loadXlsx(file.bytes)).sheet('Frozen');
    expect(ws.frozen).toEqual({ xSplit: 1, ySplit: 2 });
    expect(ws.colWidth(1) ?? 0).toBeGreaterThan(ws.colWidth(2) ?? 0);
    expect(ws.cell('A1').bold).toBe(true);
    expect(ws.cell('D3')).toMatchObject({ formula: 'SUM(B3:C3)' });
    expect(ws.rowCount).toBe(40);
  });

  test('S-FIO-06 an edit made after opening is part of the downloaded .xlsx', async ({ page }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await sheet.expectValue(0, 0, 'Item');
    // Imported column widths differ from the grid defaults, so navigate by keyboard, not pixels.
    await sheet.select(0, 0);
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowRight');
    await expect(sheet.canvas).toHaveAttribute('data-active-cell', 'B2');
    await sheet.type('99'); // Sales!B2 10 -> 99
    await sheet.expectValue(1, 3, 247.5); // D2 = 99 * 2.5
    const ws = (await loadXlsx((await downloadXlsx(page)).bytes)).sheet('Sales');
    expect(ws.cell('B2').value).toBe(99);
    expect(ws.cell('D2')).toMatchObject({ formula: 'B2*C2', result: 247.5 });
  });

  test('S-FIO-24 a formula the editor cannot calculate keeps its saved value, says so in the formula bar and is saved back unchanged', async ({
    page,
  }) => {
    // B1 is a LET formula (not in the engine) with the result Excel saved (99, not what A1 * 2 would be); B2 is an ordinary formula
    const LET = '_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)';
    const buffer = await buildXlsx({
      sheets: [
        {
          name: 'Data',
          cells: { A1: 2, B1: { formula: LET, result: 99 }, B2: { formula: 'A1*3', result: 6 } },
        },
      ],
    });
    await openViaChooser(page, OPEN, { name: 'let.xlsx', mimeType: XLSX_MIME, buffer });
    // the file holds a formula the editor cannot calculate, so Open says so first, as "kept" (not "lost")
    const dialog = page.getByRole('dialog', { name: /Import/ });
    await expect(dialog.getByTestId('import-loss-kept-list')).toContainText('cannot calculate');
    await expect(dialog.getByTestId('import-loss-list')).toHaveCount(0);
    await dialog.getByRole('button', { name: /^Import( anyway)?$/ }).click();

    // never #NAME?: the saved value is the cell's value, the file's formula text is in the formula bar
    await sheet.expectValue(0, 1, 99);
    await sheet.select(0, 1);
    await expect(sheet.formulaInput).toHaveValue(`=${LET}`);
    const note = page.getByTestId('formula-cached-only');
    await expect(note).toBeVisible();
    await expect(note).toHaveText('Saved value');
    // the staleness caveat is the tooltip and the accessible name
    await expect(note).toHaveAttribute('title', /not updated when the cells it uses change/);
    await expect(note).toHaveAttribute('aria-label', /not updated when the cells it uses change/);
    // an ordinary cell has no note
    await sheet.select(1, 1);
    await expect(note).toHaveCount(0);

    // a change of A1 recalculates B2 but not the saved value of B1
    await sheet.enter(0, 0, '10');
    await sheet.expectValue(1, 1, 30);
    await sheet.expectValue(0, 1, 99);

    // the download has the formula text and the saved result as they came
    const out = (await loadXlsx((await downloadXlsx(page)).bytes)).sheet('Data');
    expect(out.cell('B1')).toMatchObject({ formula: LET, result: 99 });
    expect(out.cell('B2')).toMatchObject({ formula: 'A1*3', result: 30 });
  });

  test('S-FIO-25 a hidden sheet has no tab; the tab menu unhides it and hides it again; the zoom menu scales the grid', async ({
    page,
  }) => {
    // an .xlsx with a visible and a hidden sheet (written here: nothing to download or convert)
    const buffer = await buildXlsx({
      sheets: [
        { name: 'Open', cells: { A1: 'visible sheet' } },
        { name: 'Quiet', hidden: true, cells: { A1: 'hidden sheet' } },
      ],
    });
    await openViaChooser(page, OPEN, { name: 'hidden-sheet.xlsx', mimeType: XLSX_MIME, buffer });

    // wait on the model, not on time: the import has run when both sheets are in the workbook
    const state = () =>
      page.evaluate(() => {
        const wb = (window as any).__spindle.workbook;
        return [...wb.sheets.values()].map((s: any) => [s.name, wb.isSheetVisible(s.id)]);
      });
    await slowExpect.poll(state).toEqual([
      ['Open', true],
      ['Quiet', false],
    ]);

    // the hidden sheet has no tab
    const tabs = page.locator('.sheet-tabs .sheet-tab');
    await slowExpect(tabs).toHaveCount(1);
    await slowExpect(tabs.first()).toHaveText('Open');
    await slowExpect(page.locator('.sheet-tabs').getByText('Quiet')).toHaveCount(0);

    // the tab menu lists it under Unhide; choosing it brings the tab back
    await tabs.first().click({ button: 'right' });
    await slowExpect(page.getByRole('menuitem', { name: 'Hide', exact: true })).toHaveAttribute(
      'aria-disabled',
      'true'
    );
    await page.getByRole('menuitem', { name: 'Unhide Quiet' }).click();
    await slowExpect.poll(state).toEqual([
      ['Open', true],
      ['Quiet', true],
    ]);
    await slowExpect(tabs).toHaveCount(2);
    await slowExpect(page.locator('.sheet-tabs').getByText('Quiet', { exact: true })).toBeVisible();
    await slowExpect(page.getByTestId('sheet-tab-menu')).toHaveCount(0);

    // hiding it again removes the tab (the file keeps state="hidden": see the XLSX tests in sheets-core)
    await page.locator('.sheet-tabs .sheet-tab', { hasText: 'Quiet' }).click({ button: 'right' });
    await page.getByRole('menuitem', { name: 'Hide', exact: true }).click();
    await slowExpect.poll(state).toEqual([
      ['Open', true],
      ['Quiet', false],
    ]);
    await slowExpect(tabs).toHaveCount(1);

    // the zoom button's menu (drawn in the page body, above the strip) sets the sheet's zoom, and the grid layer follows
    const zoomOf = () =>
      page.evaluate(() => (window as any).__spindle.workbook.getSheet().getZoom());
    await slowExpect.poll(zoomOf).toBe(100);
    await page.getByRole('button', { name: 'Zoom 100%' }).click();
    await page.getByRole('menuitemradio', { name: '150%' }).click();
    await slowExpect.poll(zoomOf).toBe(150);
    await slowExpect(page.getByTestId('sheet-zoom-layer')).toHaveAttribute('data-zoom', '150');
    await slowExpect(page.getByRole('button', { name: 'Zoom 150%' })).toBeVisible();
    await slowExpect(page.getByRole('menu', { name: 'Zoom levels' })).toHaveCount(0);
  });

  test('S-FIO-26 the tab menu opens from the keyboard: Hide, Unhide and the zoom menu work without a mouse', async ({
    page,
  }) => {
    // the file's active tab is the hidden sheet: the editor shows the next sheet that has a tab
    const buffer = await buildXlsx({
      activeTab: 1,
      sheets: [
        { name: 'Open', tabColor: 'FF00B050', cells: { A1: 'first' } },
        { name: 'Quiet', hidden: true, cells: { A1: 'hidden sheet' } },
        { name: 'Other', cells: { A1: 'third' } },
      ],
    });
    await openViaChooser(page, OPEN, { name: 'keyboard-tabs.xlsx', mimeType: XLSX_MIME, buffer });

    // wait on the model: the import has run when the three sheets are in the workbook
    const state = () =>
      page.evaluate(() => {
        const wb = (window as any).__spindle.workbook;
        return [...wb.sheets.values()].map((s: any) => [s.name, wb.isSheetVisible(s.id)]);
      });
    await slowExpect.poll(state).toEqual([
      ['Open', true],
      ['Quiet', false],
      ['Other', true],
    ]);
    const tabs = page.locator('.sheet-tabs .sheet-tab');
    await slowExpect(tabs).toHaveCount(2);

    // the active sheet was hidden in the file: the next sheet that has a tab is the active one; the colour of a tab is drawn on it
    await slowExpect(tabs.nth(1)).toHaveAttribute('aria-current', 'page');
    await slowExpect(tabs.nth(0)).not.toHaveAttribute('aria-current', 'page');
    await slowExpect(tabs.nth(0)).toHaveAttribute('data-tab-color', '#00b050');
    await slowExpect(tabs.nth(0)).toHaveCSS('border-bottom-color', 'rgb(0, 176, 80)');
    await slowExpect(tabs.nth(1)).not.toHaveAttribute('data-tab-color', /.+/);
    slowExpect(await page.evaluate(() => (window as any).__spindle.workbook.getSheet().name)).toBe(
      'Other'
    );

    // the tabs are one tab stop (the active one); the arrow keys move between them
    await slowExpect(tabs.nth(1)).toHaveAttribute('tabindex', '0');
    await slowExpect(tabs.nth(0)).toHaveAttribute('tabindex', '-1');
    await tabs.nth(1).focus();
    await page.keyboard.press('ArrowLeft');
    await slowExpect(tabs.nth(0)).toBeFocused();
    await slowExpect(tabs.nth(0)).toHaveAttribute('tabindex', '0');

    // Shift+F10 opens the menu of the focused tab, with focus inside it; Enter on Hide hides the sheet and focus goes to the tab of the active sheet
    await page.keyboard.press('Shift+F10');
    const menu = page.getByTestId('sheet-tab-menu');
    await slowExpect(menu).toBeVisible();
    await slowExpect(page.getByRole('menuitem', { name: 'Hide', exact: true })).toBeFocused();
    await page.keyboard.press('Enter');
    await slowExpect.poll(state).toEqual([
      ['Open', false],
      ['Quiet', false],
      ['Other', true],
    ]);
    await slowExpect(menu).toHaveCount(0);
    await slowExpect(tabs).toHaveCount(1);
    await slowExpect(tabs.first()).toBeFocused();

    // the Context Menu key opens it again; Escape closes it and gives focus back to the tab
    await page.keyboard.press('ContextMenu');
    await slowExpect(page.getByRole('menuitem', { name: 'Unhide Quiet' })).toBeVisible();
    await page.keyboard.press('Escape');
    await slowExpect(menu).toHaveCount(0);
    await slowExpect(tabs.first()).toBeFocused();
    // (Hide is disabled on the only tab, so focus starts on the first Unhide; the arrow keys reach the next)
    await page.keyboard.press('Shift+F10');
    await slowExpect(page.getByRole('menuitem', { name: 'Hide', exact: true })).toHaveAttribute(
      'aria-disabled',
      'true'
    );
    await slowExpect(page.getByRole('menuitem', { name: 'Unhide Open' })).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await slowExpect(page.getByRole('menuitem', { name: 'Unhide Quiet' })).toBeFocused();
    await page.keyboard.press('Space');
    await slowExpect.poll(state).toEqual([
      ['Open', false],
      ['Quiet', true],
      ['Other', true],
    ]);
    await slowExpect(menu).toHaveCount(0);
    await slowExpect(tabs).toHaveCount(2);

    // the zoom button: ArrowDown opens its menu on the current step; arrows move; Enter chooses; focus is back on the button
    const zoomOf = () =>
      page.evaluate(() => (window as any).__spindle.workbook.getSheet().getZoom());
    await slowExpect.poll(zoomOf).toBe(100);
    const zoom = page.getByTestId('sheet-zoom');
    await zoom.focus();
    await page.keyboard.press('ArrowDown');
    await slowExpect(page.getByRole('menuitemradio', { name: '100%' })).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowDown');
    await slowExpect(page.getByRole('menuitemradio', { name: '150%' })).toBeFocused();
    await page.keyboard.press('Enter');
    await slowExpect.poll(zoomOf).toBe(150);
    await slowExpect(page.getByRole('menu', { name: 'Zoom levels' })).toHaveCount(0);
    await slowExpect(page.getByRole('button', { name: 'Zoom 150%' })).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Escape');
    await slowExpect(page.getByRole('menu', { name: 'Zoom levels' })).toHaveCount(0);
    await slowExpect(page.getByRole('button', { name: 'Zoom 150%' })).toBeFocused();
  });

  test('S-FIO-27 a click on the grid at 150% and at 50% selects the cell under the pointer', async ({
    page,
  }) => {
    const layer = page.getByTestId('sheet-zoom-layer');
    // the screen position of a cell's centre at a zoom: the grid is laid out at the unzoomed size and scaled by the page
    const at = async (zoom: number, row: number, col: number) => {
      const box = await sheet.canvas.boundingBox();
      if (!box) throw new Error('canvas not laid out');
      return {
        x: box.x + (HEADER_W + col * COL_W + COL_W / 2) * zoom,
        y: box.y + (HEADER_H + row * ROW_H + ROW_H / 2) * zoom,
      };
    };
    for (const [percent, row, col] of [
      [150, 3, 2],
      [150, 7, 1],
      [50, 12, 4],
      [50, 1, 0],
    ] as const) {
      await page.getByTestId('sheet-zoom').click();
      await page.getByRole('menuitemradio', { name: `${percent}%`, exact: true }).click();
      // wait on the DOM the zoom is applied to, not on time
      await slowExpect(layer).toHaveAttribute('data-zoom', String(percent));
      const p = await at(percent / 100, row, col);
      await page.mouse.click(p.x, p.y);
      const label = `${String.fromCharCode(65 + col)}${row + 1}`;
      await slowExpect(sheet.canvas).toHaveAttribute('data-active-cell', label);
      await slowExpect
        .poll(() => sheet.modelSelection())
        .toMatchObject({ ranges: [{ startRow: row, startCol: col, endRow: row, endCol: col }] });
    }
  });

  test('S-FIO-28 a workbook with a defined name and a print area opens without a warning, the formula that uses the name follows its cell, and the download keeps both', async ({
    page,
  }) => {
    const buffer = await buildXlsx({
      sheets: [{ name: 'Data', cells: { A1: 2, B1: { formula: 'Base*3', result: 6 } } }],
      definedNames: [
        { name: 'Base', value: 'Data!$A$1' },
        { name: '_xlnm.Print_Area', localSheetId: 0, value: 'Data!$A$1:$B$2' },
      ],
    });
    // (no confirmation: nothing in the file is lost)
    await openViaChooser(page, OPEN, { name: 'names.xlsx', mimeType: XLSX_MIME, buffer });
    const names = () =>
      page.evaluate(() =>
        (window as any).__spindle.workbook
          .getDefinedNames()
          .map((n: any) => `${n.name}=${n.refersTo}`)
      );
    await slowExpect.poll(names).toEqual(['Base=Data!$A$1', '_xlnm.Print_Area=Data!$A$1:$B$2']);
    await sheet.expectValue(0, 1, 6);
    await sheet.select(0, 1);
    await expect(sheet.formulaInput).toHaveValue('=Base*3');
    await sheet.enter(0, 0, '5');
    await sheet.expectValue(0, 1, 15);
    const out = await loadXlsx((await downloadXlsx(page)).bytes);
    expect(out.definedNames.map((n) => n.name).sort()).toEqual(['Base', '_xlnm.Print_Area']);
    // the print area is the built-in name local to the sheet (the first of the file)
    expect(out.definedNames.find((n) => n.name === '_xlnm.Print_Area')).toMatchObject({
      localSheetId: 0,
      value: 'Data!$A$1:$B$2',
    });
    expect(out.sheet('Data').cell('B1')).toMatchObject({ formula: 'Base*3', result: 15 });
  });

  test('S-FIO-30 a workbook with a chart and a pivot table keeps them: the preserved content button lists them (and works from the keyboard), the download holds their parts byte for byte, and the re-opened file still has them', async ({
    page,
  }) => {
    const root = path.resolve(__dirname, '../../fixtures/xlsx');
    const original = await JSZip.loadAsync(await readFile(path.join(root, 'pivots-slicers.xlsx')));
    const chartFile = await readFile(path.join(root, 'charts.xlsx'));
    const confirm = async () => {
      // (what the editor keeps but does not show is told before the file replaces the open one: nothing is lost, so the one button)
      await page
        .getByRole('dialog', { name: /Import/ })
        .getByRole('button', { name: /^Import( anyway)?$/ })
        .click();
    };
    const button = page.getByTestId('preserved-content-button');
    const panel = page.getByTestId('preserved-content-panel');

    // a chart: the button is there, and the keyboard opens and closes the list
    await openViaChooser(page, OPEN, {
      name: 'charts.xlsx',
      mimeType: XLSX_MIME,
      buffer: chartFile,
    });
    await confirm();
    await slowExpect(button).toHaveText('Preserved content (1)');
    await button.focus();
    await page.keyboard.press('Enter');
    await expect(panel).toBeVisible();
    await expect(page.getByTestId('preserved-sheet')).toContainText('charts (kept, not editable)');
    await page.keyboard.press('Escape');
    await expect(panel).toBeHidden();
    await expect(button).toBeFocused();

    // a pivot table and a slicer: what the workbook keeps and what the sheet keeps are listed apart
    await openViaChooser(page, OPEN, {
      name: 'pivots-slicers.xlsx',
      mimeType: XLSX_MIME,
      buffer: Buffer.from(await original.generateAsync({ type: 'uint8array' })),
    });
    await confirm();
    await slowExpect(button).toHaveText(/Preserved content \(\d+\)/);
    await button.focus();
    await page.keyboard.press('Space');
    await expect(page.getByTestId('preserved-workbook')).toContainText('pivot caches');
    await page.getByTestId('preserved-content-close').click();
    await expect(panel).toBeHidden();

    // the download: the parts of the pivot table, the cache, the records and the slicer are in it, as they were
    const file = await downloadXlsx(page);
    const saved = await JSZip.loadAsync(file.bytes);
    const kept = Object.keys(original.files).filter((n) =>
      /^xl\/(pivotTables|pivotCache|slicers|slicerCaches)\/[^/]+\.xml$/.test(n)
    );
    expect(kept.length).toBeGreaterThanOrEqual(5);
    for (const name of kept) {
      expect(saved.file(name), name).not.toBeNull();
      expect(
        Buffer.from(await (saved.file(name) as JSZip.JSZipObject).async('uint8array')).equals(
          Buffer.from(await (original.file(name) as JSZip.JSZipObject).async('uint8array'))
        ),
        name
      ).toBe(true);
    }

    // and the file opens again with the same content kept
    await openViaChooser(page, OPEN, asUpload(file, XLSX_MIME));
    await confirm();
    await slowExpect(button).toHaveText(/Preserved content \(\d+\)/);
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-31 a row inserted above kept sparklines moves them in the download, a column deleted from their data shrinks them onto the columns that stay', async ({
    page,
  }) => {
    const sparkRanges = async (file: Downloaded) =>
      [
        ...(
          await (
            (
              await JSZip.loadAsync(file.bytes)
            ).file('xl/worksheets/sheet1.xml') as JSZip.JSZipObject
          ).async('string')
        ).matchAll(/<xm:(?:sqref|f)>([^<]*)<\/xm:(?:sqref|f)>/g),
      ].map((m) => m[1]);
    await openViaChooser(page, OPEN, {
      name: 'sparklines.xlsx',
      mimeType: XLSX_MIME,
      buffer: await readFile(path.resolve(__dirname, '../../fixtures/xlsx/sparklines.xlsx')),
    });
    await page
      .getByRole('dialog', { name: /Import/ })
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();
    const button = page.getByTestId('preserved-content-button');
    await slowExpect(button).toHaveText('Preserved content (1)');

    // a row inserted above row 1 (the cell menu): the sparklines and their data are one row down in the file
    const p = await sheet.cellCenter(0, 0);
    await page.mouse.click(p.x, p.y, { button: 'right' });
    await page.getByText('Insert Row Above').click();
    const moved = await sparkRanges(await downloadXlsx(page));
    expect(moved.slice(0, 4)).toEqual(['Sparks!B3:E3', 'F3', 'Sparks!B4:E4', 'F4']);
    await button.click();
    await expect(page.getByTestId('preserved-in-place')).toBeHidden();
    await page.keyboard.press('Escape');

    // a column deleted that holds the first column of the data: the ranges shrink onto the columns that stay
    const q = await sheet.cellCenter(0, 1);
    await page.mouse.click(q.x, q.y, { button: 'right' });
    await page.getByText('Delete Column', { exact: true }).click();
    await button.click();
    // (the list is rendered first: the sparklines are in it, and nothing told, in place or kept-anchor is)
    await expect(page.getByTestId('preserved-sheet')).toContainText(
      'extensions (sparklines, slicers, conditional formats)'
    );
    await expect(page.getByText('xlsx.package.keptAnchor')).toHaveCount(0);
    await page.keyboard.press('Escape');
    const shrunk = await sparkRanges(await downloadXlsx(page));
    expect(shrunk.slice(0, 4)).toEqual(['Sparks!B3:D3', 'E3', 'Sparks!B4:D4', 'E4']);
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-32 every column of a kept sparkline range deleted: the fragment stays where the file had it and the list tells it with xlsx.package.keptAnchor', async ({
    page,
  }) => {
    const sparkRanges = async (file: Downloaded) =>
      [
        ...(
          await (
            (
              await JSZip.loadAsync(file.bytes)
            ).file('xl/worksheets/sheet1.xml') as JSZip.JSZipObject
          ).async('string')
        ).matchAll(/<xm:(?:sqref|f)>([^<]*)<\/xm:(?:sqref|f)>/g),
      ].map((m) => m[1]);
    await openViaChooser(page, OPEN, {
      name: 'sparklines.xlsx',
      mimeType: XLSX_MIME,
      buffer: await readFile(path.resolve(__dirname, '../../fixtures/xlsx/sparklines.xlsx')),
    });
    await page
      .getByRole('dialog', { name: /Import/ })
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();
    const button = page.getByTestId('preserved-content-button');
    await slowExpect(button).toHaveText('Preserved content (1)');

    // the four data columns (B..E) deleted one after the other: the range shrinks each time, then nothing of it stays
    const q = await sheet.cellCenter(0, 1);
    for (let i = 0; i < 4; i++) {
      await page.mouse.click(q.x, q.y, { button: 'right' });
      await page.getByText('Delete Column', { exact: true }).click();
    }
    await button.click();
    const told = page.getByTestId('preserved-told');
    // (the whole line: its id, where, which range, and that it stays where the file had it)
    await expect(told).toContainText(
      'xlsx.package.keptAnchor: sheet "Sparks", extensions (sparklines, slicers, conditional formats) Sparks!B2:E2: the rows or columns the range covered were all deleted, so it stays where the file had it.'
    );
    await page.keyboard.press('Escape');
    const kept = await sparkRanges(await downloadXlsx(page));
    expect(kept[0]).toBe('Sparks!B2:E2');
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-33 a workbook with pictures and a chart: the pictures are drawn read only, the chart and the shape are labelled placeholders over the grid, the keyboard still moves the selection, and the download keeps every part', async ({
    page,
  }) => {
    const root = path.resolve(__dirname, '../../fixtures/xlsx');
    const original = await JSZip.loadAsync(await readFile(path.join(root, 'grid-objects.xlsx')));
    await openViaChooser(page, OPEN, {
      name: 'grid-objects.xlsx',
      mimeType: XLSX_MIME,
      buffer: await readFile(path.join(root, 'grid-objects.xlsx')),
    });
    await page
      .getByRole('dialog', { name: /Import/ })
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();

    // the overlay is in the page as DOM: a picture is an image with the alternative text of the file, the chart is a placeholder whose label is text
    const objects = page.getByTestId('grid-objects');
    await slowExpect(objects).toBeVisible();
    const png = objects.getByRole('img', { name: 'Red square' });
    await expect(png).toBeVisible();
    await expect
      .poll(() => png.evaluate((el: HTMLImageElement) => el.complete && el.naturalWidth))
      .toBe(32);
    await expect(objects.getByRole('img', { name: 'Cropped photo' })).toBeVisible();
    await expect(objects.getByRole('img', { name: 'Hostile SVG' })).toBeVisible();
    await expect(objects.getByText('Chart (kept, not editable)')).toBeVisible();
    await expect(objects.getByText('Shape (kept, not editable)')).toBeVisible();
    await expect(objects.getByText('Text box (kept, not editable)')).toBeVisible();
    // the picture in a format no browser draws is a placeholder too
    await expect(objects.getByText('Picture (kept, not drawn)')).toBeVisible();
    // (the script of the SVG that is only the svgBlip of the picture "Hostile SVG" is never loaded: the PNG is the picture. An SVG as the primary image is S-FIO-34.)
    expect(
      await page.evaluate(
        () => (window as unknown as { __spindleSvgScriptRan?: boolean }).__spindleSvgScriptRan
      )
    ).toBeUndefined();
    // nothing in the overlay takes the pointer or the focus
    expect(await objects.evaluate((el) => getComputedStyle(el).pointerEvents)).toBe('none');
    expect(await objects.locator('[tabindex]').count()).toBe(0);

    // the grid is used as it was: a click selects a cell and the keys move the selection
    await sheet.clickCell(0, 0);
    await expect.poll(() => sheet.selectionLabel()).toBe('A1');
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowRight');
    await expect.poll(() => sheet.selectionLabel()).toBe('B2');

    // the list says what is kept, the pictures as shown and read only
    await page.getByTestId('preserved-content-button').click();
    await expect(page.getByTestId('preserved-sheet')).toContainText(
      'pictures (shown, not editable)'
    );
    await expect(page.getByTestId('preserved-sheet')).toContainText('charts (kept, not editable)');
    await page.keyboard.press('Escape');

    // the download keeps the parts of the pictures and of the chart, as they were
    const file = await downloadXlsx(page);
    const saved = await JSZip.loadAsync(file.bytes);
    const kept = Object.keys(original.files).filter((n) => /^xl\/(media|charts)\/[^/]+$/.test(n));
    // (five pictures and the chart, and the PNG that is the picture of the SVG with a script as its svgBlip extension)
    expect(kept.length).toBe(7);
    for (const name of kept) {
      expect(saved.file(name), name).not.toBeNull();
      expect(
        Buffer.from(await (saved.file(name) as JSZip.JSZipObject).async('uint8array')).equals(
          Buffer.from(await (original.file(name) as JSZip.JSZipObject).async('uint8array'))
        ),
        name
      ).toBe(true);
    }
    expect(saved.file('xl/drawings/drawing1.xml')).not.toBeNull();
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-34 pictures whose primary image is an SVG: the seven that are not purely graphical (a script and a nested PNG, character references, a nested PNG hidden between a comment or a text that hold xmlns=", a blur filter, a chain of 300 clip paths used by 300 rects, a dash array in a style) are placeholders (no image element, no script, no decoding, and shown at once: the chain freezes a browser for seconds if it is drawn), and the plain one is drawn', async ({
    page,
  }) => {
    const root = path.resolve(__dirname, '../../fixtures/xlsx');
    const file = await readFile(path.join(root, 'grid-hostile-svg.xlsx'));
    await openViaChooser(page, OPEN, {
      name: 'grid-hostile-svg.xlsx',
      mimeType: XLSX_MIME,
      buffer: file,
    });
    await page
      .getByRole('dialog', { name: /Import/ })
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();
    const imported = Date.now();

    const objects = page.getByTestId('grid-objects');
    await slowExpect(objects).toBeVisible();
    // the plain SVG is an image, and it is decoded by the browser (it has its size)
    const plain = objects.getByRole('img', { name: 'Plain SVG' });
    await expect(plain).toBeVisible();
    await expect
      .poll(() => plain.evaluate((el: HTMLImageElement) => el.complete && el.naturalWidth))
      .toBeGreaterThan(0);
    // the two that load other content are placeholders: no image element is made for either, so the browser never reads the SVG, never runs its script and never decodes what it holds
    await expect(objects.getByRole('img', { name: 'Script SVG' })).toHaveCount(0);
    for (const name of [
      'Entity SVG',
      'Comment SVG',
      'Text SVG',
      'Filter SVG',
      'Clip chain SVG',
      'Style dash SVG',
    ])
      await expect(objects.getByRole('img', { name })).toHaveCount(0);
    await expect(objects.getByText('Picture (kept, not drawn)')).toHaveCount(7);
    // (the chain of clip paths is not drawn, so the tab is not held by it: all are in view within a bound that a drawn chain, 9 to 19 s in Chrome, would miss. The decision itself is asserted by the unit tests)
    expect(Date.now() - imported).toBeLessThan(8000);
    // the only image in the overlay is the plain one, and no element of it has a background
    await expect(objects.locator('img')).toHaveCount(1);
    expect(
      await objects.evaluate(
        (el) =>
          [...el.querySelectorAll('*')].filter(
            (e) => getComputedStyle(e).backgroundImage !== 'none'
          ).length
      )
    ).toBe(0);
    // give the page time to run anything a browser would have run, then look at the flag the script sets
    await page.waitForTimeout(500);
    expect(
      await page.evaluate(
        () => (window as unknown as { __spindleSvgScriptRan?: boolean }).__spindleSvgScriptRan
      )
    ).toBeUndefined();

    // the list says seven pictures are kept and not drawn (and one is shown), and the download keeps all eight images as they were
    await page.getByTestId('preserved-content-button').click();
    await expect(page.getByTestId('preserved-sheet')).toContainText(
      'pictures (shown, not editable)'
    );
    await expect(page.getByTestId('preserved-sheet')).toContainText(
      'pictures (kept, not drawn) (7)'
    );
    await page.keyboard.press('Escape');
    const original = await JSZip.loadAsync(file);
    const saved = await JSZip.loadAsync((await downloadXlsx(page)).bytes);
    const kept = Object.keys(original.files).filter((n) => /^xl\/media\/[^/]+$/.test(n));
    expect(kept).toHaveLength(8);
    for (const name of kept) {
      expect(saved.file(name), name).not.toBeNull();
      expect(
        Buffer.from(await (saved.file(name) as JSZip.JSZipObject).async('uint8array')).equals(
          Buffer.from(await (original.file(name) as JSZip.JSZipObject).async('uint8array'))
        ),
        name
      ).toBe(true);
    }
    expect(pageErrors).toEqual([]);
  });

  // The grid-svg-budget fixture with its heavy part (image2.svg) replaced and more SVG parts added, each a picture of its own at `size` px from row `row`.
  async function svgBudgetFile(
    heavy: string,
    extra: Array<{ svg: string; name: string; w: number; h: number; row: number }>,
    heavySize?: { w: number; h: number }
  ): Promise<Buffer> {
    const root = path.resolve(__dirname, '../../fixtures/xlsx');
    const zip = await JSZip.loadAsync(await readFile(path.join(root, 'grid-svg-budget.xlsx')));
    zip.file('xl/media/image2.svg', heavy);
    let rels = await (zip.file('xl/drawings/_rels/drawing1.xml.rels') as JSZip.JSZipObject).async(
      'string'
    );
    let drawing = await (zip.file('xl/drawings/drawing1.xml') as JSZip.JSZipObject).async('string');
    const anchors = drawing.match(/<xdr:oneCellAnchor>.*?<\/xdr:oneCellAnchor>/g) as string[];
    expect(anchors).toHaveLength(4);
    if (heavySize !== undefined)
      drawing = drawing.replace(
        anchors[1],
        anchors[1].replace(
          `cx="${1200 * 9525}" cy="${800 * 9525}"`,
          `cx="${heavySize.w * 9525}" cy="${heavySize.h * 9525}"`
        )
      );
    let added = '';
    extra.forEach((e, i) => {
      zip.file(`xl/media/extra${i}.svg`, e.svg);
      rels = rels.replace(
        '</Relationships>',
        `<Relationship Id="rIdX${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/extra${i}.svg"/></Relationships>`
      );
      added += anchors[1]
        .replace(/r:embed="[^"]*"/, `r:embed="rIdX${i}"`)
        .replace(`cx="${1200 * 9525}" cy="${800 * 9525}"`, `cx="${e.w * 9525}" cy="${e.h * 9525}"`)
        .replace(/<xdr:row>\d+<\/xdr:row>/, `<xdr:row>${e.row}</xdr:row>`)
        .replace(
          /cNvPr id="\d+" name="[^"]*" descr="[^"]*"/,
          `cNvPr id="${400 + i}" name="${e.name}" descr="${e.name}"`
        );
    });
    drawing = drawing.replace('</xdr:wsDr>', `${added}</xdr:wsDr>`);
    zip.file('xl/drawings/_rels/drawing1.xml.rels', rels);
    zip.file('xl/drawings/drawing1.xml', drawing);
    return zip.generateAsync({ type: 'nodebuffer' });
  }
  async function openSvgBudgetFile(page: Page, buffer: Buffer): Promise<void> {
    await openViaChooser(page, OPEN, {
      name: 'grid-svg-paint.xlsx',
      mimeType: XLSX_MIME,
      buffer,
    });
    await page
      .getByRole('dialog', { name: /Import/ })
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();
  }
  // a tick every 50 ms in the page: the longest gap between two is how long the page did not answer (reset it with `__gap = 0`)
  const startTicks = (page: Page) =>
    page.evaluate(() => {
      const w = window as unknown as { __gap: number };
      w.__gap = 0;
      let last = performance.now();
      setInterval(() => {
        const now = performance.now();
        w.__gap = Math.max(w.__gap, now - last);
        last = now;
      }, 50);
    });

  const NS = 'xmlns="http://www.w3.org/2000/svg"';
  const GRADIENT =
    '<linearGradient id="g"><stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#00f"/></linearGradient>';
  const polylines = (n: number): string =>
    `<svg ${NS} viewBox="0 0 1000 1000"><defs>${GRADIENT}</defs><g stroke="url(#g)" fill="url(#g)" stroke-width="900" stroke-linejoin="round" opacity=".6">${'<polyline points="1,1 999,500 1,999"/>'.repeat(n)}</g></svg>`;
  // the shape of a gradient the budget admits at 1000 x 600 (0.4 MP): n rects of two stops (one of them; a polyline with a wide stroke and an opacity layer is over it)
  const gradientRects = (n: number): string =>
    `<svg ${NS} viewBox="0 0 1000 1000"><defs>${GRADIENT}</defs><g fill="url(#g)">${'<rect x="0" y="0" width="1000" height="1000"/>'.repeat(n)}</g></svg>`;
  let seed = 1;
  const rnd = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 1000;
  const lpath = (n: number, digits = false): string => {
    let d = 'M1 1 L';
    for (let i = 0; i < n; i++) d += digits ? `${rnd() % 10} ${rnd() % 10} ` : `${rnd()} ${rnd()} `;
    return d;
  };
  // whether sniffImage draws an SVG of the text at a bitmap of `px` pixels, and the most of a shape that it does
  // (a picture is admitted by the paint bound of a picture, a chart by the tighter one of a chart)
  const admittedAt = (svg: string, px: number, over = svgOverBudget): boolean => {
    const info = sniffImage(Buffer.from(svg));
    return info.refused === undefined && info.weight !== undefined && !over(info.weight, px);
  };
  const largest = (make: (n: number) => string, px: number, over = svgOverBudget): number => {
    let lo = 0;
    let hi = 1;
    while (hi < 8192 && admittedAt(make(hi), px, over)) [lo, hi] = [hi, hi * 2];
    while (hi - lo > 1) {
      const mid = (lo + hi) >> 1;
      if (admittedAt(make(mid), px, over)) lo = mid;
      else hi = mid;
    }
    return lo;
  };
  // the review-8 path: one path of about 99 KB of random segments, evenodd, a stroke of 40, round joins, 50% opacity (7.1 s in a canvas of 1200 x 800)
  const r8Path = (): string =>
    `<svg ${NS} viewBox="0 0 1000 1000"><path fill="#369" fill-rule="evenodd" stroke="#000" stroke-width="40" stroke-linejoin="round" opacity=".5" d="${lpath(24000, true)}"/></svg>`;

  test('S-FIO-35 an SVG is painted once into a bitmap and the page keeps answering: the worst shape the paint budget admits at a large box (a rect with a gradient of two stops) is drawn within a bound on the gap between two ticks of the page, a scroll shows the same bitmap, and the shapes of reviews 7 and 8 (1,800 polylines; one path of 99 KB, evenodd and a wide stroke) are labelled placeholders that paint nothing', async ({
    page,
  }) => {
    // the heavy part of the fixture becomes the most polylines the budget admits at 1000 x 600 px (it is charged as the bitmap of that box)
    const worstN = largest(gradientRects, 1000 * 600);
    expect(worstN).toBeGreaterThan(0);
    expect(admittedAt(gradientRects(worstN + 1), 1000 * 600)).toBe(false);
    const file = await svgBudgetFile(
      gradientRects(worstN),
      [
        { svg: polylines(1800), name: 'Review 7', w: 1200, h: 800, row: 2 },
        { svg: r8Path(), name: 'Review 8', w: 1200, h: 800, row: 3 },
      ],
      { w: 1000, h: 600 }
    );
    await startTicks(page);
    await openSvgBudgetFile(page, file);

    const objects = page.getByTestId('grid-objects');
    await slowExpect(objects).toBeVisible();
    // the worst admitted shape is drawn (as the PNG bitmap it is painted into, never the SVG), and decoded at the size of its box
    const worst = objects.getByRole('img', { name: 'Heavy chart', exact: true });
    await expect(worst).toBeVisible();
    const src = await worst.getAttribute('src');
    expect(src?.startsWith('data:image/png;base64,')).toBe(true);
    // (the bitmap is the box taken down by halves until its pixels fit the view, its longer side at a bucket (4.4% apart): 1000 x 600 in a view of 0.6 million pixels or more, so the size depends on the window)
    const [naturalW, naturalH] = await worst.evaluate((el: HTMLImageElement) => [
      el.naturalWidth,
      el.naturalHeight,
    ]);
    expect(naturalW).toBeLessThanOrEqual(1000);
    expect(naturalW).toBeGreaterThan(40);
    expect(Math.abs(naturalH - (naturalW * 600) / 1000)).toBeLessThanOrEqual(1);
    // the shapes of reviews 7 and 8 are placeholders that name the loss id; no image element is made for them
    await expect(objects.getByRole('img', { name: 'Review 7' })).toHaveCount(0);
    await expect(objects.getByRole('img', { name: 'Review 8' })).toHaveCount(0);
    await expect(
      objects.getByText('an SVG over the paint budget of one picture, xlsx.images.svgOverBudget')
    ).toHaveCount(2);
    // the page answered while all this was painted (a paint of the shape of review 7 at this size takes 1.5 s and more, and of review 8 7 s)
    const gap = await page.evaluate(() => (window as unknown as { __gap: number }).__gap);
    expect(gap, `the longest gap between two ticks of the page: ${gap} ms`).toBeLessThan(2500);

    // a scroll paints no SVG: the same bitmap is shown
    const box = (await sheet.canvas.boundingBox()) as { x: number; y: number };
    await page.mouse.move(box.x + 300, box.y + 200);
    for (const dy of [60, 60, -60]) {
      await page.mouse.wheel(0, dy);
      await expect.poll(() => worst.getAttribute('src')).toBe(src);
    }
    expect(await worst.getAttribute('src')).toBe(src);
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-36 the worst SVG the paint budget admits of each shape paints in under 250 ms at its box (800 x 500 px, the 0.4 MP of the largest bitmap, unless it names a smaller; decode and PNG encode included, the first paint on a fresh page, cold), and the path of review 8 and the text of review 9 are refused', async ({
    page,
    browser,
    browserName,
  }) => {
    // five fresh contexts for each of the families, on every engine
    test.setTimeout(600_000);
    const rects = (n: number, a: string): string =>
      Array.from({ length: n }, () => `<rect ${a} x="0" y="0" width="1000" height="1000"/>`).join(
        ''
      );
    const doc = (body: string, defs = ''): string =>
      `<svg ${NS} viewBox="0 0 1000 1000"><defs>${defs}</defs>${body}</svg>`;
    const stops = (n: number): string =>
      Array.from(
        { length: n },
        (_, i) =>
          `<stop offset="${(i / n).toFixed(4)}" stop-color="#${((i * 977) % 4096).toString(16).padStart(3, '0')}"/>`
      ).join('');
    const clipped = (clip: string, uses = 3): string =>
      doc(
        Array.from(
          { length: uses },
          () => '<rect clip-path="url(#c)" width="1000" height="1000" fill="#369"/>'
        ).join(''),
        `<clipPath id="c">${clip}</clipPath>`
      );
    const glyphs = (n: number, from: number): string =>
      Array.from({ length: n }, (_, i) => String.fromCodePoint(from + i)).join('');
    const alnum = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz';
    // n distinct letters (the model admits 24)
    const letters = (n: number): string => alnum.slice(0, Math.min(n, alnum.length));
    const text = (n: number, size: number, chars: string, attrs = ''): string =>
      doc(`<text x="0" y="900" font-size="${size}" fill="#369"${attrs}>${chars}</text>`);
    const GRAD_SPREAD = (open: string, close: string): string => `${open}${stops(40)}${close}`;
    const grads = (n: number, def: string): string =>
      doc(`<g fill="url(#g)">${rects(n, '')}</g>`, def);
    // a family is a shape of n units, painted into a canvas of its own box (at the 800 x 500 px of the largest bitmap, 0.4 MP, unless it names one: a box under 250,000 px is charged as that)
    type Family =
      | ((n: number) => string)
      | { make: (n: number) => string; box: [number, number]; refused?: boolean };
    const BIG: [number, number] = [800, 500];
    const families: Record<string, Family> = {
      // review 14: text is admitted up to a tenth of its picture (the data says 109 ms at most on WebKit over every sweep, against 138 at 0.5 and 279 at 2.67) and 24 distinct glyphs
      'text, distinct letters, size 100 (a tenth of the picture)': (n) => text(n, 100, letters(n)),
      'text, distinct letters, size 12': (n) => text(n, 12, letters(n)),
      'text, distinct letters, stroke 4 and opacity .5': (n) =>
        text(n, 100, letters(n), ' stroke="#000" stroke-width="4" opacity=".5"'),
      'text, distinct letters, inside a clip path': (n) =>
        doc(
          `<g clip-path="url(#c)"><text x="0" y="900" font-size="100" fill="#369">${letters(n)}</text></g>`,
          '<clipPath id="c"><rect width="1000" height="1000"/></clipPath>'
        ),
      'text, one glyph repeated, size 100': (n) => text(n, 100, 'W'.repeat(n)),
      'text, letters at a scale of 3 (a transform)': (n) =>
        doc(
          `<g transform="scale(3)"><text x="0" y="300" font-size="33" fill="#369">${letters(n)}</text></g>`
        ),
      ...Object.fromEntries(
        [12, 50, 100].map((size) => [
          `text, size sweep ${size}, distinct letters`,
          { make: (n: number) => text(n, size, letters(n)), box: BIG },
        ])
      ),
      'rects, linear gradient of a tiny vector, repeat, 2 stops (600 x 400)': {
        make: (n) =>
          grads(
            n,
            `<linearGradient id="g" x1="0" y1="0" x2=".001" y2=".001" spreadMethod="repeat">${stops(2)}</linearGradient>`
          ),
        box: [600, 400],
      },
      'refused, not painted: one rect, plain radial gradient, 2 stops (600 x 400)': {
        make: (n) =>
          grads(
            n,
            '<radialGradient id="g"><stop offset="0" stop-color="#fff"/><stop offset="1" stop-color="#36c"/></radialGradient>'
          ),
        box: [600, 400],
        refused: true,
      },
      'small box 500 x 500 (the 250,000 px floor): letters, size 100': {
        make: (n) => text(n, 100, letters(n)),
        box: [500, 500],
      },
      'small box 600 x 400: letters, size 100, stroke 4': {
        make: (n) => text(n, 100, letters(n), ' stroke="#000" stroke-width="4"'),
        box: [600, 400],
      },
      'small box 500 x 500: distinct letters at size 12': {
        make: (n) => text(n, 12, letters(n)),
        box: [500, 500],
      },
      'path, plain fill': (n) => doc(`<path fill="#369" d="${lpath(n)}"/>`),
      'path, stroke 40, round joins': (n) =>
        doc(
          `<path fill="none" stroke="#000" stroke-width="40" stroke-linejoin="round" stroke-linecap="round" d="${lpath(n)}"/>`
        ),
      'path, stroke 900': (n) =>
        doc(
          `<path fill="none" stroke="#000" stroke-width="900" stroke-linejoin="round" d="${lpath(n)}"/>`
        ),
      'path, evenodd fill': (n) => doc(`<path fill="#369" fill-rule="evenodd" d="${lpath(n)}"/>`),
      'path of review 8 (evenodd, stroke 40, opacity .5)': (n) =>
        doc(
          `<path fill="#369" fill-rule="evenodd" stroke="#000" stroke-width="40" stroke-linejoin="round" opacity=".5" d="${lpath(n)}"/>`
        ),
      'rects, full cover': (n) => doc(rects(n, 'fill="#369"')),
      'rects, stroke 1e9': (n) =>
        doc(
          rects(n, 'fill="#369" stroke="#000" stroke-width="1000000000" stroke-linejoin="round"')
        ),
      'rects, gradient of 2 stops (600 x 400)': {
        make: (n) =>
          doc(
            `<g fill="url(#g)">${rects(n, '')}</g>`,
            `<linearGradient id="g">${stops(2)}</linearGradient>`
          ),
        box: [600, 400],
      },
      'rects, opacity layers': (n) =>
        doc(
          rects(
            n,
            'fill="#369" stroke="#000" stroke-width="10" stroke-linejoin="round" opacity=".6"'
          )
        ),
      'groups of opacity, a rect with fill and stroke opacity in each': (n) =>
        doc(
          Array.from(
            { length: n },
            () =>
              '<g opacity=".6"><rect width="1000" height="1000" fill="#369" stroke="#000" stroke-width="10" fill-opacity=".5" stroke-opacity=".5"/></g>'
          ).join('')
        ),
      'text, stacked, size 100, stroke 4': (n) =>
        doc(
          `<text x="0" y="900" font-size="100" fill="#369" stroke="#000" stroke-width="4" stroke-linejoin="round">${Array.from({ length: n }, () => '<tspan x="0" y="900">W</tspan>').join('')}</text>`
        ),
      'text, one run, characters placed one by one': (n) =>
        doc(
          `<text x="${Array.from({ length: Math.min(n, 1999) }, () => '0').join(' ')}" y="900" font-size="100" fill="#369" stroke="#000" stroke-width="4">${'W'.repeat(Math.min(n, 1999))}</text>`
        ),
      'clip path, n uses of a clip of one circle': (n) =>
        clipped('<circle cx="500" cy="500" r="300"/>', n),
      'clip path of one path, 3 uses': (n) => clipped(`<path d="${lpath(n)}"/>`),
      'clip path of one evenodd path, 3 uses (600 x 400)': {
        make: (n) => clipped(`<path clip-rule="evenodd" d="${lpath(n)}"/>`),
        box: [600, 400],
      },
      'clip path of circles, 3 uses': (n) =>
        clipped(
          Array.from({ length: n }, () => `<circle cx="${rnd()}" cy="${rnd()}" r="300"/>`).join('')
        ),
    };
    // (the five 'cold' paints of a family run in fresh contexts inside ONE browser process, so what only the first paint of a process pays, WebKit's first radial gradient or first fallback glyph (hundreds of milliseconds), shows on the first paint of the process and not on the other four: the gate is on every one of the five, and the median is the calibration)
    const COLD_RUNS = 5;
    const measured: string[] = [];
    const medians: number[] = [];
    let worstMs = 0;
    for (const [name, family] of Object.entries(families)) {
      const { make, box, refused } =
        typeof family === 'function'
          ? { make: family, box: BIG, refused: false }
          : { refused: false, ...family };
      // a refused shape is not painted (a radial gradient: the first one a WebKit process paints costs 240 to 335 ms whatever it holds, so the budget refuses it and the editor never paints it): the gate asserts that it is refused
      const n = refused ? 1 : largest(make, box[0] * box[1]);
      expect.soft(n, name).toBeGreaterThan(0);
      seed = 1;
      const svg = make(n);
      expect.soft(admittedAt(svg, box[0] * box[1]), name).toBe(!refused);
      if (refused) continue;
      // each family on FIVE fresh contexts and pages in turn (an engine's glyph and gradient caches are cold: the first paint is the one a user sees; the page warms up the browser's first arc and clip paint at idle, which is product behaviour, and the gate adds no warm-up of its own): the five cold times are recorded; every one must be under 250 ms (the bound), and the median is the calibration output (166 ms on WebKit, the 250 ms bound with a margin of 1.5), printed and annotated, not asserted (a shared runner swings 2 to 4 times on the same content)
      const times: number[] = [];
      for (let k = 0; k < COLD_RUNS; k++) {
        const fresh = await browser.newContext();
        try {
          times.push(
            await (
              await fresh.newPage()
            ).evaluate(
              async ({ svg, w, h }) => {
                const t0 = performance.now();
                const img = new Image();
                img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
                await img.decode();
                const canvas = document.createElement('canvas');
                canvas.width = w;
                canvas.height = h;
                (canvas.getContext('2d') as CanvasRenderingContext2D).drawImage(img, 0, 0, w, h);
                canvas.toDataURL('image/png');
                return performance.now() - t0;
              },
              { svg, w: box[0], h: box[1] }
            )
          );
        } finally {
          await fresh.close();
        }
      }
      const sorted = [...times].sort((x, y) => x - y).map(Math.round);
      const cold = sorted[sorted.length - 1];
      const median = sorted[Math.floor(sorted.length / 2)];
      worstMs = Math.max(worstMs, cold);
      medians.push(median);
      const line = `${name}: n=${n}, ${svg.length} bytes, ${box[0]}x${box[1]}, cold x${COLD_RUNS} ${times.map(Math.round)} ms, median ${median} ms`;
      measured.push(line);
      console.log(`S-FIO-36 ${browserName} ${line}`);
      // (soft: every family is measured and printed in one run, the failures are all of them)
      expect.soft(cold, `${name}: ${times.map(Math.round)} ms`).toBeLessThan(250);
    }
    test.info().annotations.push({
      type: 'measured',
      description: `${measured.join('; ')}; worst cold ${worstMs} ms; worst median ${Math.max(...medians)} ms`,
    });
    console.log(
      `S-FIO-36 ${browserName} worst cold ${worstMs} ms, worst median ${Math.max(...medians)} ms`
    );

    // the shapes whose one painted element is over the budget at every box (a radial gradient that spreads or has a focal point, 40 stops: 194 to 224 ms in WebKit at 0.24 MP for one rect; text of a size far past the picture): kept, not drawn
    const refusedShapes: Record<string, string> = {
      'one rect, radial gradient with a focal point, reflect, 40 stops': grads(
        1,
        GRAD_SPREAD(
          '<radialGradient id="g" cx=".5" cy=".5" r=".5" fx=".99" fy=".99" spreadMethod="reflect">',
          '</radialGradient>'
        )
      ),
      'one rect, radial gradient of a tiny radius, repeat, 40 stops': grads(
        1,
        GRAD_SPREAD('<radialGradient id="g" r=".002" spreadMethod="repeat">', '</radialGradient>')
      ),
      'one rect, plain radial gradient, 40 stops': grads(
        1,
        GRAD_SPREAD('<radialGradient id="g">', '</radialGradient>')
      ),
      'one rect, plain radial gradient, 2 stops': grads(
        1,
        '<radialGradient id="g"><stop offset="0" stop-color="#fff"/><stop offset="1" stop-color="#36c"/></radialGradient>'
      ),
      'two distinct emoji at size 2000': text(2, 2000, glyphs(2, 0x1f300)),
      // review 14: the worst cold paints over every sweep (ASCII at 0.3 232 ms, 0.8 279 ms, with a stroke of 30 261 ms, at a scale of 3 180 ms, four times the picture 141 ms) and a gradient of 40 stops (257 ms for two rects)
      'ASCII at size 300': text(5, 300, 'abcde'),
      'ASCII at size 800': text(5, 800, 'abcde'),
      'ASCII at size 101 (past a tenth)': text(1, 101, 'a'),
      'ASCII, stroke 30 and opacity .5, size 600': text(
        5,
        600,
        'abcde',
        ' stroke="#000" stroke-width="30" opacity=".5"'
      ),
      'ASCII at a scale of 3, size 266': doc(
        '<g transform="scale(3)"><text x="0" y="300" font-size="266" fill="#369">abcde</text></g>'
      ),
      'more than 24 distinct letters at size 12': text(25, 12, letters(25)),
      // a gradient for a stroke is a placeholder at every box, with one shape (the polyline of review 7 is that shape: a wide round stroke, an opacity layer)
      'one polyline, gradient fill and stroke 900, opacity .6': doc(
        `<g stroke="url(#g)" fill="url(#g)" stroke-width="900" stroke-linejoin="round" stroke-linecap="round" opacity=".6"><polyline points="1,1 999,500 1,999 500,3 7,990"/></g>`,
        GRADIENT
      ),
      'one rect, gradient stroke 10': doc(
        '<rect x="0" y="0" width="1000" height="1000" fill="none" stroke="url(#g)" stroke-width="10"/>',
        GRADIENT
      ),
      // a gradient of more than two stops is a placeholder at every box, whatever its shapes
      ...Object.fromEntries(
        [3, 16, 40].map((k) => [
          `rects, gradient of ${k} stops`,
          grads(1, `<linearGradient id="g">${stops(k)}</linearGradient>`),
        ])
      ),
    };
    for (const [name, svg] of Object.entries(refusedShapes))
      for (const px of [800 * 500, 600 * 400, 500 * 500, 150 * 100, 1])
        expect(admittedAt(svg, px), `${name}, ${px} px`).toBe(false);

    // text that holds a glyph at or above U+0080 (an emoji, a symbol, CJK, Cyrillic, accented Latin) is a placeholder at every box and size: the first one a WebKit process paints costs 180 to 300 ms whatever it is (the cold sweeps of S16 showed it for emoji, arrows, CJK and accented Latin alike, far above ASCII letters)
    for (const [name, svg] of Object.entries({
      'one emoji at 1000': text(1, 1000, glyphs(1, 0x1f300)),
      'one emoji at 12': text(1, 12, glyphs(1, 0x1f300)),
      'one emoji at 800': text(1, 800, glyphs(1, 0x1f300)),
      'one arrow': text(1, 800, glyphs(1, 0x2190)),
      'one CJK glyph at 800': text(1, 800, glyphs(1, 0x4e00)),
      'one CJK glyph at 12': text(1, 12, glyphs(1, 0x4e00)),
      'one accented Latin letter at 100': text(1, 100, '\u00e9'),
      'ten accented Latin letters at 300': text(10, 300, glyphs(10, 0xc0)),
      'one Cyrillic letter': text(1, 100, 'Ж'),
      'one emoji in a clip path': doc(
        `<g clip-path="url(#c)"><text x="0" y="900" font-size="800" fill="#369">${glyphs(1, 0x1f300)}</text></g>`,
        '<clipPath id="c"><rect width="1000" height="1000"/></clipPath>'
      ),
      'a gradient of 100 stops, one rect': grads(
        1,
        `<linearGradient id="g">${stops(100)}</linearGradient>`
      ),
    }))
      for (const px of [800 * 500, 1500 * 1000, 600 * 400, 150 * 100, 1])
        expect(admittedAt(svg, px), `${name}, ${px} px`).toBe(false);

    // the path of review 8 (7.1 s in a canvas of 1200 x 800) is refused at that box and at any other
    seed = 1;
    const r8 = sniffImage(Buffer.from(r8Path()));
    expect(r8).toMatchObject({ format: 'svg', elements: 2 });
    for (const px of [1200 * 800, 1500 * 1000, 100 * 100, 1])
      expect(svgOverBudget(r8.weight as number, px)).toBe(true);

    // the text of review 9 (distinct glyphs at a large size: 4.4 s for 816 of them at 1500 x 1000, and a crash at 5000) is refused at every box, and so is a size that is not a plain number
    for (const [count, size] of [
      [80, 1000],
      [816, 1000],
      [80, 5000],
      [20, 1000000],
    ] as const)
      for (const px of [1500 * 1000, 600 * 400, 150 * 100, 1]) {
        const info = sniffImage(Buffer.from(text(count, size, glyphs(count, 0x4e00))));
        expect(
          info.weight !== undefined && svgOverBudget(info.weight, px),
          `${count} CJK glyphs at ${size}, ${px} px`
        ).toBe(true);
      }
    // ASCII text of a size past four times the picture, or that is not a plain number, is refused by its size alone
    for (const size of ['5000', '1000000', '1e99', '5em'])
      for (const px of [1500 * 1000, 600 * 400, 1]) {
        const info = sniffImage(
          Buffer.from(doc(`<text x="0" y="900" font-size="${size}" fill="#369">${alnum}</text>`))
        );
        expect(
          info.weight !== undefined && svgOverBudget(info.weight, px),
          `ASCII at ${size}, ${px} px`
        ).toBe(true);
      }
    // text in a root that slices (review 11: the glyph is scaled by the larger of the two ratios of the box, 30000 x 50 or 1500 x 1000) has no bound: refused at every box
    for (const view of ['0 0 30000 50', '0 0 1000 1000', '0 0 50 30000'])
      for (const px of [30000 * 50, 1500 * 1000, 50 * 30000, 1])
        expect(
          svgOverBudget(
            sniffImage(
              Buffer.from(
                `<svg ${NS} viewBox="${view}" preserveAspectRatio="xMidYMid slice"><text x="0" y="40" font-size="40" fill="#369">W</text></svg>`
              )
            ).weight as number,
            px
          ),
          `${view} at ${px} px`
        ).toBe(true);
    for (const size of ['2em', '50%', 'large', '1e999'])
      expect(
        svgOverBudget(
          sniffImage(Buffer.from(doc(`<text font-size="${size}">a</text>`))).weight as number,
          1
        ),
        size
      ).toBe(true);
  });

  test('S-FIO-37 40 distinct SVGs in view that together are more than the bitmap cache holds are painted once each and the page goes idle: the paint count stays flat, a scroll paints none, and the page answers', async ({
    page,
  }) => {
    // each paint ends in a PNG encode of a canvas: the number of those is the number of SVG paints
    await page.evaluate(() => {
      const w = window as unknown as { __paints: number };
      w.__paints = 0;
      const real = HTMLCanvasElement.prototype.toDataURL;
      HTMLCanvasElement.prototype.toDataURL = function (...args: Parameters<typeof real>) {
        w.__paints++;
        return real.apply(this, args);
      };
    });
    // 40 parts of one rect each, of 40 colours (distinct bytes: distinct parts), each a picture of 1000 x 480 px: 77 MB decoded, more than the 64 MiB the cache holds
    const parts = Array.from({ length: 40 }, (_, i) => ({
      svg: `<svg ${NS} viewBox="0 0 10 10"><rect width="10" height="10" fill="#${(0x100000 + i * 997).toString(16)}"/></svg>`,
      name: `Cell ${i}`,
      w: 1000,
      h: 480,
      row: 1 + (i % 4),
    }));
    await startTicks(page);
    await openSvgBudgetFile(page, await svgBudgetFile(polylines(20), parts));
    const objects = page.getByTestId('grid-objects');
    await slowExpect(objects).toBeVisible();
    for (const p of parts)
      await expect(objects.getByRole('img', { name: p.name, exact: true })).toBeVisible();
    const paints = (): Promise<number> =>
      page.evaluate(() => (window as unknown as { __paints: number }).__paints);
    // settled: the count does not move while the page stays as it is, nor while it scrolls
    await expect
      .poll(async () => {
        const a = await paints();
        await page.waitForTimeout(500);
        return (await paints()) === a;
      })
      .toBe(true);
    const settled = await paints();
    // (each of the 40 once, the fixture's own parts, and a size the first renders may have asked for before the window had its size)
    expect(settled).toBeGreaterThanOrEqual(40);
    expect(settled).toBeLessThanOrEqual(80);
    await page.evaluate(() => ((window as unknown as { __gap: number }).__gap = 0));
    const box = (await sheet.canvas.boundingBox()) as { x: number; y: number };
    await page.mouse.move(box.x + 300, box.y + 200);
    for (const dy of [60, 60, -60]) await page.mouse.wheel(0, dy);
    await page.waitForTimeout(2500);
    expect(await paints()).toBe(settled);
    const gap = await page.evaluate(() => (window as unknown as { __gap: number }).__gap);
    expect(gap, `the longest gap between two ticks of the page while idle: ${gap} ms`).toBeLessThan(
      1000
    );
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-38 the worst chart the paint budget admits of each kind (column, bar, line, pie, a few series and as many categories as the budget allows, an ordinary one, and many series of few points: 20 lines of 2 points, 24 lines of one point, 24 columns of one and of two categories; a pie of at most 12 slices, the most a sheet draws, and one of 3) paints in under 250 ms at its box (800 x 500 px, 0.4 MP; decode and PNG encode included, the first paint on a fresh page, cold, five times each): a chart is geometry only, its text is not painted', async ({
    browser,
    browserName,
  }) => {
    test.setTimeout(300_000);
    // (the box of the largest bitmap: the chart is drawn at its box, and painted into a bitmap of at most 0.4 MP)
    const BOX: [number, number] = [800, 500];
    const chartOf = (kind: ChartKind, series: number, n: number): string =>
      renderChartImage(
        {
          kind,
          title: 'Sales',
          legend: series > 1,
          categories: Array.from({ length: n }, (_, i) => `C${i + 1}`),
          series: Array.from({ length: series }, (_, k) => ({
            name: `S${k + 1}`,
            values: Array.from({ length: n }, (_, i) => ((i * 7 + k * 3) % 23) + 1),
          })),
        },
        { width: BOX[0], height: BOX[1] }
      ).svg;
    // the families: the most categories the model admits at the box, and an ordinary chart of each kind
    const families: Record<string, { svg: string; admitted: boolean }> = {};
    for (const [kind, series] of [
      ['column', 1],
      ['column', 4],
      ['bar', 2],
      ['line', 1],
      ['line', 3],
      ['pie', 1],
    ] as const) {
      // (a pie is also capped at the slices a sheet draws: the paint weight alone admits more)
      const n = Math.min(
        kind === 'pie' ? MAX_PIE_SLICES : 2000,
        largest((k) => chartOf(kind, series, k), BOX[0] * BOX[1], chartPaintOver)
      );
      expect.soft(n, `${kind} x ${series}`).toBeGreaterThan(0);
      families[`${kind}, ${series} series, ${n} categories (the most admitted)`] = {
        svg: chartOf(kind, series, n),
        admitted: true,
      };
    }
    for (const [kind, series, n] of [
      ['column', 2, 4],
      ['bar', 1, 6],
      ['line', 2, 12],
      ['pie', 1, 3],
    ] as const)
      families[`${kind}, ${series} series, ${n} categories (ordinary)`] = {
        svg: chartOf(kind, series, n),
        admitted: true,
      };
    // many series of few points (a polyline for each series: the weight is in the series, not the points), up to the legend's 24 entries; a column chart of one category and 24 series
    for (const [kind, series, n] of [
      ['line', 20, 2],
      ['line', 24, 1],
      ['column', 24, 1],
      ['column', 24, 2],
    ] as const)
      families[`${kind}, ${series} series, ${n} categories (many series, few points)`] = {
        svg: chartOf(kind, series, n),
        admitted: true,
      };
    const COLD_RUNS = 5;
    const medians: number[] = [];
    let worstMs = 0;
    for (const [name, { svg, admitted }] of Object.entries(families)) {
      expect.soft(admittedAt(svg, BOX[0] * BOX[1], chartPaintOver), name).toBe(admitted);
      // the chart's SVG holds no text (the labels are the page's): nothing a font does is in the paint
      expect.soft(svg, name).not.toContain('<text');
      const times: number[] = [];
      for (let k = 0; k < COLD_RUNS; k++) {
        const fresh = await browser.newContext();
        try {
          times.push(
            await (
              await fresh.newPage()
            ).evaluate(
              async ({ svg, w, h }) => {
                const t0 = performance.now();
                const img = new Image();
                img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
                await img.decode();
                const canvas = document.createElement('canvas');
                canvas.width = w;
                canvas.height = h;
                (canvas.getContext('2d') as CanvasRenderingContext2D).drawImage(img, 0, 0, w, h);
                canvas.toDataURL('image/png');
                return performance.now() - t0;
              },
              { svg, w: BOX[0], h: BOX[1] }
            )
          );
        } finally {
          await fresh.close();
        }
      }
      const sorted = [...times].sort((x, y) => x - y).map(Math.round);
      const cold = sorted[sorted.length - 1];
      const median = sorted[Math.floor(sorted.length / 2)];
      worstMs = Math.max(worstMs, cold);
      medians.push(median);
      console.log(
        `S-FIO-38 ${browserName} ${name}: ${svg.length} bytes, cold x${COLD_RUNS} ${times.map(Math.round)} ms, median ${median} ms`
      );
      expect.soft(cold, `${name}: ${times.map(Math.round)} ms`).toBeLessThan(250);
    }
    test.info().annotations.push({
      type: 'measured',
      description: `worst cold ${worstMs} ms; worst median ${Math.max(...medians)} ms`,
    });
    console.log(
      `S-FIO-38 ${browserName} worst cold ${worstMs} ms, worst median ${Math.max(...medians)} ms`
    );

    // one more category than the most admitted is over the budget at this box (the budget decides, the paint is not tried)
    for (const [kind, series] of [
      ['column', 4],
      ['line', 3],
      ['pie', 1],
    ] as const) {
      const n = largest((k) => chartOf(kind, series, k), BOX[0] * BOX[1], chartPaintOver);
      if (n < 2000)
        expect(admittedAt(chartOf(kind, series, n + 1), BOX[0] * BOX[1], chartPaintOver)).toBe(
          false
        );
    }
    // a pie of one slice more than a sheet draws is over the cap, whatever its weight (the weight alone would admit more)
    expect(
      pieOver({
        kind: 'pie',
        legend: false,
        categories: [],
        series: [{ name: 'S', values: Array(MAX_PIE_SLICES).fill(1) }],
      })
    ).toBe(false);
    expect(
      pieOver({
        kind: 'pie',
        legend: false,
        categories: [],
        series: [{ name: 'S', values: Array(MAX_PIE_SLICES + 1).fill(1) }],
      })
    ).toBe(true);
  });

  test('S-FIO-39 a workbook with a bar chart and a pie chart (and others): the charts are drawn read only from their cached values as images named by the chart, with their text over them, the charts that are not drawn are labelled placeholders, the keyboard still moves the selection, and the download keeps every chart part byte for byte', async ({
    page,
  }) => {
    // (nine charts of 500 x 280 px in two columns: the page is as large as they are)
    await page.setViewportSize({ width: 1700, height: 1500 });
    const root = path.resolve(__dirname, '../../fixtures/xlsx');
    const original = await JSZip.loadAsync(await readFile(path.join(root, 'grid-charts.xlsx')));
    await openViaChooser(page, OPEN, {
      name: 'grid-charts.xlsx',
      mimeType: XLSX_MIME,
      buffer: await readFile(path.join(root, 'grid-charts.xlsx')),
    });
    await page
      .getByRole('dialog', { name: /Import/ })
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();

    const objects = page.getByTestId('grid-objects');
    await slowExpect(objects).toBeVisible();
    const drawn = async (name: RegExp) => {
      const img = objects.getByRole('img', { name });
      await expect(img).toBeVisible();
      // (the bitmap the chart's geometry was painted into: a PNG data URL, decoded)
      await expect
        .poll(() => img.evaluate((el: HTMLImageElement) => el.complete && el.naturalWidth > 0))
        .toBe(true);
      expect(await img.getAttribute('src')).toMatch(/^data:image\/png;base64,/);
      return img;
    };
    // the bar chart and the pie chart: images named by the chart (its title, kind and series, as saved), not the placeholder text
    await drawn(
      /^Revenue by region: bar chart, 1 series \(Revenue\), 4 categories, as saved in the file\. Revenue by region$/
    );
    await drawn(
      /^Market share: pie chart, 1 series \(Share\), 4 categories, as saved in the file\. Market share by product$/
    );
    await drawn(
      /^Quarterly sales: column chart, 2 series \(North, South\), 4 categories, as saved in the file\./
    );
    await drawn(
      /^Monthly trend: line chart, 2 series \(Visits, Orders\), 6 categories, as saved in the file\./
    );
    // a chart whose labels are not ASCII is drawn too: its text is the page's
    await drawn(/^Umsätze in € \(日本\): column chart/);
    // the text of the charts is text in the overlay, hidden from a reader (the image has the name)
    const texts = objects.getByTestId('grid-chart-labels');
    await expect(texts.first()).toHaveAttribute('aria-hidden', 'true');
    await expect(objects.getByText('Quarterly sales', { exact: true })).toBeVisible();
    await expect(objects.getByText('Umsätze in € (日本)', { exact: true })).toBeVisible();
    await expect(objects.getByText('Zürich', { exact: true })).toBeVisible();
    // no markup in the page: no svg element anywhere in the overlay
    expect(await objects.locator('svg').count()).toBe(0);
    // the charts that are not drawn are placeholders with their labels: a scatter chart, a stacked chart, a chart with no cached values, and the chart over the paint budget (told with its stable id)
    await expect(
      objects.getByText('Chart (kept, not editable): A scatter chart: not drawn')
    ).toBeVisible();
    await expect(
      objects.getByText('Chart (kept, not editable): A stacked column chart: not drawn')
    ).toBeVisible();
    await expect(
      objects.getByText('Chart (kept, not editable): A chart with no cached values')
    ).toBeVisible();
    await expect(
      objects.getByText(
        'Chart (kept, not drawn: too costly to draw, over the chart paint budget, xlsx.charts.overBudget): A chart of 400 points: over the paint budget'
      )
    ).toBeVisible();
    // nothing in the overlay takes the pointer or the focus
    expect(await objects.evaluate((el) => getComputedStyle(el).pointerEvents)).toBe('none');
    expect(await objects.locator('[tabindex]').count()).toBe(0);

    // the grid is used as it was: a click selects a cell and the keys move the selection
    await sheet.clickCell(0, 0);
    await expect.poll(() => sheet.selectionLabel()).toBe('A1');
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowRight');
    await expect.poll(() => sheet.selectionLabel()).toBe('B2');

    // the list says what is kept, and the chart over the budget is told on its own line
    await page.getByTestId('preserved-content-button').click();
    await expect(page.getByTestId('preserved-sheet')).toContainText('charts (kept, not editable)');
    await page.keyboard.press('Escape');

    // the download keeps every chart part as it was (drawing a chart changes nothing in the file)
    const file = await downloadXlsx(page);
    const saved = await JSZip.loadAsync(file.bytes);
    const kept = Object.keys(original.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n));
    expect(kept.length).toBe(9);
    for (const name of kept) {
      expect(saved.file(name), name).not.toBeNull();
      expect(
        Buffer.from(await (saved.file(name) as JSZip.JSZipObject).async('uint8array')).equals(
          Buffer.from(await (original.file(name) as JSZip.JSZipObject).async('uint8array'))
        ),
        name
      ).toBe(true);
    }
    expect(pageErrors).toEqual([]);
  });

  test('S-FIO-07 CSV with quotes, commas and newlines opens into the right cells', async ({
    page,
  }) => {
    await openFixture(page, 'quoting.csv');
    await sheet.expectValue(0, 0, 'id');
    const [s] = await dumpWorkbook(page);
    expect(s.name).toBe('Sheet1');
    expect(s.cells.B2.value).toBe('Smith, John');
    expect(s.cells.C2.value).toBe('He said "hello" twice');
    expect(s.cells.D2.value).toBe(1234.5);
    expect(s.cells.B3.value).toBe('Multi\nline cell');
    expect(s.cells.C3.value).toBe('Line one\nLine two');
    expect(s.cells.D3.value).toBe(-7);
    expect(s.cells.C4).toBeUndefined(); // empty field stays empty
    expect(s.cells.B5.value).toBe('  padded  ');
    expect(s.cells.D5.value).toBe('007'); // leading zeros survive as text
    expect(s.cells.B6.value).toBe('=1+1 text'); // text, not a live formula
    expect(s.cells.B6.formula).toBeUndefined();
    expect(s.cells.C6.value).toBe('quote " at end"');
    expect(s.cells.D6.value).toBe('1e3');
  });

  test('S-FIO-08 CSV -> CSV: the downloaded text is valid CSV that re-opens to the same cells @smoke', async ({
    page,
  }) => {
    await openFixture(page, 'quoting.csv');
    await sheet.expectValue(0, 0, 'id');
    const original = await dumpWorkbook(page);
    const file = await downloadCsv(page);
    expect(file.fileName).toBe('quoting.csv');
    expect(file.bytes.toString('utf8')).toBe(
      [
        'id,name,notes,amount',
        '1,"Smith, John","He said ""hello"" twice",1234.5',
        '2,"Multi\nline cell","Line one\nLine two",-7',
        '3,plain,,0.1',
        '4,  padded  ,"trailing comma,",007',
        // The export prefixes a quote to a text cell starting with "=" (CSV-injection guard).
        `5,'=1+1 text,"quote "" at end""",1e3`,
      ].join('\n')
    );
    await openViaChooser(page, OPEN, asUpload(file, 'text/csv'));
    await expect.poll(async () => (await dumpWorkbook(page))[0].cells.B6?.value).toBe("'=1+1 text");
    const reopened = (await dumpWorkbook(page))[0];
    // Everything except the guarded formula-looking cell is identical.
    delete reopened.cells.B6;
    const expected = original[0];
    delete expected.cells.B6;
    expect(reopened.cells).toEqual(expected.cells);
  });

  test('S-FIO-09 unicode CSV (accents, CJK, emoji, RTL, CRLF) round-trips byte for byte', async ({
    page,
  }) => {
    await openFixture(page, 'unicode.csv');
    await expect.poll(async () => (await dumpWorkbook(page))[0].cells.B2?.value).toBe('Café crème');
    const [s] = await dumpWorkbook(page);
    expect(s.cells.C2.value).toBe("à la carte, s'il vous plaît");
    expect(s.cells.B4.value).toBe('こんにちは世界');
    expect(s.cells.B5.value).toBe('你好，世界');
    expect(s.cells.B6.value).toBe('🚀 Launch 🎉');
    expect(s.cells.C6.value).toBe('family 👨‍👩‍👧‍👦, and flag 🇯🇵');
    expect(s.cells.B7.value).toBe('مرحبا بالعالم');
    expect(s.cells.B8.value).toBe('שלום עולם');

    const file = await downloadCsv(page);
    const text = file.bytes.toString('utf8');
    // Same content; the export normalises CRLF to LF and drops the trailing newline.
    const source = (await import('node:fs')).readFileSync(fixture('unicode.csv'), 'utf8');
    expect(text).toBe(source.replace(/\r\n/g, '\n').replace(/\n$/, ''));
  });

  test('S-FIO-10 XLSX -> CSV exports only the active sheet, with raw (unformatted) numbers', async ({
    page,
  }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await sheet.expectValue(0, 0, 'Item');
    const csv = (await downloadCsv(page)).bytes.toString('utf8').split('\n');
    expect(csv[0]).toBe('Item,Qty,Price,Total,Share,Date,Weight');
    expect(csv[1].split(',').filter((_, i) => i !== 3 && i !== 4)).toEqual([
      'Widget',
      '10',
      '2.5',
      '45366',
      '1234.5',
    ]);
    expect(csv.join('\n')).not.toContain('Sales total'); // the Costs sheet is not included
  });

  // https://github.com/b32n/spindle/issues/77: CSV export used to write the formula text (guarded as `'=B2*C2`).
  test('S-FIO-14 XLSX -> CSV exports computed values for formula cells', async ({ page }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await sheet.expectValue(0, 0, 'Item');
    const csv = (await downloadCsv(page)).bytes.toString('utf8').split('\n');
    expect(csv[1]).toBe('Widget,10,2.5,25,0.25,45366,1234.5');
    expect(csv[4]).toBe('Total,22,,100,1,,');
  });

  test('S-FIO-15 XLSX export opens on the sheet that was active when downloading', async ({
    page,
  }) => {
    await openFixture(page, 'styled-multisheet.xlsx');
    await page.getByText('Costs', { exact: true }).click();
    await sheet.expectValue(0, 1, 100);
    const wb = await loadXlsx((await downloadXlsx(page)).bytes);
    expect(wb.sheetNames).toEqual(['Sales', 'Costs', 'Notes ünï']);
    expect(wb.activeTab).toBe(1);
  });

  test('S-FIO-11 CSV -> XLSX: values, text with newlines/unicode and numbers survive', async ({
    page,
  }) => {
    await openFixture(page, 'quoting.csv');
    await sheet.expectValue(0, 0, 'id');
    const ws = (await loadXlsx((await downloadXlsx(page)).bytes)).sheets[0];
    expect(ws.cell('B2').value).toBe('Smith, John');
    expect(ws.cell('B3').value).toBe('Multi\nline cell');
    expect(ws.cell('D2').value).toBe(1234.5);
    expect(ws.cell('D5').value).toBe('007');
    expect(ws.cell('D6').value).toBe('1e3');
  });

  test('S-FIO-12 semicolon- and tab-delimited CSV are not split unless the person accepts the detected delimiter (Import anyway keeps one column)', async ({
    page,
  }) => {
    // "Import anyway" reads with commas, so a European (semicolon) export lands in column A (S-FIO-20 accepts the delimiter instead).
    await openFixture(page, 'semicolon.csv');
    await sheet.expectValue(0, 0, 'name;qty;price');
    await openFixture(page, 'tabs.tsv.csv');
    await sheet.expectValue(0, 0, 'name\tqty\tprice');
  });

  test('S-FIO-13 opening a 10,000-row CSV stays within budget and the grid stays usable', async ({
    page,
  }, testInfo) => {
    const rows = ['id,name,value'];
    for (let i = 1; i <= 10_000; i++) rows.push(`${i},"Row ${i}, with comma",${i * 3}`);
    const started = Date.now();
    await openViaChooser(page, OPEN, {
      name: 'big.csv',
      mimeType: 'text/csv',
      buffer: Buffer.from(rows.join('\n')),
    });
    await sheet.expectValue(0, 0, 'id');
    await expect
      .poll(async () =>
        page.evaluate(() => (window as any).__spindle.workbook.getCellValue(undefined, 10_000, 2))
      )
      .toBe(30_000);
    const loadMs = Date.now() - started;
    testInfo.annotations.push({ type: 'load-ms', description: String(loadMs) });
    expect(loadMs, 'open + render of 10k rows').toBeLessThan(10_000);

    // Still responsive: select and edit a cell, then export everything.
    await sheet.enter(2, 1, 'edited');
    await sheet.expectValue(2, 1, 'edited');
    const csv = (await downloadCsv(page)).bytes.toString('utf8').split('\n');
    expect(csv).toHaveLength(10_001);
    expect(csv[0]).toBe('id,name,value');
    expect(csv[2]).toBe('2,edited,6');
    expect(csv[10_000]).toBe('10000,"Row 10000, with comma",30000');
  });

  test('S-FIO-40 a .tsv opens split at tabs, and UTF-16 and UTF-8 CSV with or without a byte order mark open as their text, with no dialog', async ({
    page,
  }) => {
    const text = 'name,qty,é\nWidget,10,日本\n';
    const utf16 = (le: boolean, bom: boolean) => {
      const out: number[] = bom ? (le ? [0xff, 0xfe] : [0xfe, 0xff]) : [];
      for (const ch of text) {
        const c = ch.charCodeAt(0);
        out.push(...(le ? [c & 255, c >> 8] : [c >> 8, c & 255]));
      }
      return Buffer.from(out);
    };
    await openViaChooser(page, OPEN, {
      name: 'data.tsv',
      mimeType: 'text/tab-separated-values',
      buffer: Buffer.from('name\tqty\n"a\tb"\t2\n'),
    });
    await sheet.expectValue(0, 1, 'qty');
    await sheet.expectValue(1, 0, 'a\tb');
    await sheet.expectValue(1, 1, 2);
    const files = [
      ['utf8-bom.csv', Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(text)])],
      ['utf16le-bom.csv', utf16(true, true)],
      ['utf16be-bom.csv', utf16(false, true)],
      ['utf16le.csv', utf16(true, false)],
      ['utf16be.csv', utf16(false, false)],
    ] as const;
    for (const [name, buffer] of files) {
      await openViaChooser(page, OPEN, { name, mimeType: 'text/csv', buffer });
      await sheet.expectValue(0, 0, 'name');
      await sheet.expectValue(0, 2, 'é');
      await sheet.expectValue(1, 2, '日本');
      await expect(page.getByRole('dialog')).toHaveCount(0);
    }
  });

  test('S-FIO-41 the Download menu writes semicolon, tab and every-field-quoted text, and each re-opens to the same cells', async ({
    page,
  }) => {
    await openViaChooser(page, OPEN, {
      name: 'mix.csv',
      mimeType: 'text/csv',
      buffer: Buffer.from('name,note,qty\n"a;b","x\ty",1.5\n=1+1 text,"say ""hi""",-3\n'),
    });
    await sheet.expectValue(1, 0, 'a;b');
    const semicolon = await download(page, /^Semicolon-separated values/);
    expect(semicolon.fileName).toBe('mix.csv');
    expect(semicolon.bytes.toString('utf8')).toBe(
      `name;note;qty\n"a;b";x\ty;1.5\n'=1+1 text;"say ""hi""";-3`
    );
    const tsv = await download(page, /^Tab-separated values/);
    expect(tsv.fileName).toBe('mix.tsv');
    expect(tsv.bytes.toString('utf8')).toBe(
      `name\tnote\tqty\na;b\t"x\ty"\t1.5\n'=1+1 text\t"say ""hi"""\t-3`
    );
    const quoted = await download(page, /^CSV with every field quoted/);
    expect(quoted.bytes.toString('utf8')).toBe(
      `"name","note","qty"\n"a;b","x\ty","1.5"\n"'=1+1 text","say ""hi""","-3"`
    );
    // each one opens again, into the same cells (the tab one by its extension, the others by accepting the delimiter the dialog offers)
    await openViaChooser(page, OPEN, {
      name: tsv.fileName,
      mimeType: 'text/tab-separated-values',
      buffer: tsv.bytes,
    });
    await sheet.expectValue(1, 0, 'a;b');
    await sheet.expectValue(1, 1, 'x\ty');
    await sheet.expectValue(1, 2, 1.5);
    await sheet.expectValue(2, 1, 'say "hi"');
    await openViaChooser(page, OPEN, { name: 'q.csv', mimeType: 'text/csv', buffer: quoted.bytes });
    await sheet.expectValue(2, 1, 'say "hi"');
    await sheet.expectValue(2, 2, -3);
    await openViaChooser(page, OPEN, {
      name: 's.csv',
      mimeType: 'text/csv',
      buffer: semicolon.bytes,
    });
    await page.getByRole('button', { name: 'Split at semicolons' }).click();
    await sheet.expectValue(1, 0, 'a;b');
    await sheet.expectValue(2, 1, 'say "hi"');
  });
});
