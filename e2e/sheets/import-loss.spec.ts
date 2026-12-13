import { test, expect, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { SheetsPage } from '../support/sheets';
import { openViaChooser, fixture } from '../support/file-io';

const OPEN = 'Open file (.xlsx, .csv, .tsv)';

type Opened = {
  fileName: string;
  loss: { format: string; items: Array<{ id: string; count: number }> };
};
const lastOpened = (page: Page) =>
  page.evaluate(() => (window as unknown as { __lastOpened?: Opened }).__lastOpened);

/**
 * A copy of the frozen-header fixture with a conditional format rule the editor does not apply (a colour scale of four stops: valid for the file format, so it keeps the rule as written and reports it, beside a `cellIs` rule it applies,
 * `xlsx.conditionalFormatting`; the rules it models, a `cellIs` for one, are applied and not reported; a rule of a type the file format does not define is not kept, `xlsx.cf.unsupported`) and a macro project
 * bolted on (what neither the editor nor the file it saves keeps).
 */
async function lossyXlsx(): Promise<{ name: string; mimeType: string; buffer: Buffer }> {
  const zip = await JSZip.loadAsync(
    (await import('node:fs')).readFileSync(fixture('generated-frozen.xlsx'))
  );
  const path = Object.keys(zip.files).find((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))!;
  const xml = await zip.file(path)!.async('string');
  zip.file(
    path,
    xml.replace(
      '</sheetData>',
      `</sheetData><conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1"><colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale></cfRule><cfRule type="cellIs" priority="2" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>`
    )
  );
  zip.file('xl/vbaProject.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]));
  return {
    name: 'features.xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: Buffer.from(await zip.generateAsync({ type: 'uint8array' })),
  };
}

test.describe('sheets: import loss report and confirmation', () => {
  let sheet: SheetsPage;
  const dialog = (page: Page) => page.getByRole('dialog', { name: /Import/ });
  test.beforeEach(async ({ page }) => {
    await page.route(/fonts\.b32n\.io/, (r) => r.abort());
    sheet = new SheetsPage(page);
  });

  test('S-FIO-16 a file with unsupported features asks first, listing what would be lost', async ({
    page,
  }) => {
    await sheet.goto();
    await openViaChooser(page, OPEN, await lossyXlsx());
    await expect(dialog(page)).toBeVisible();
    await expect(dialog(page).getByRole('heading')).toHaveText('Import “features.xlsx”?');
    const items = dialog(page).getByTestId('import-loss-list').locator('li');
    // (the macro project is lost; the rule the editor keeps as written and does not apply is kept, not lost)
    await expect(items).toHaveCount(1);
    await expect(items.filter({ hasText: 'macro' })).toHaveCount(1);
    const kept = dialog(page).getByTestId('import-loss-kept-list').locator('li');
    await expect(kept).toHaveCount(1);
    await expect(kept.filter({ hasText: 'conditional formatting' })).toHaveCount(1);
    // (one rule of the two: the cellIs rule is applied and is not listed)
    await expect(kept.filter({ hasText: /^\s*1 ×.*conditional formatting/ })).toHaveCount(1);
    // Nothing has been replaced yet.
    await sheet.expectValue(0, 0, 'Product');
  });

  test('S-FIO-17 Cancel (and Escape) keep the open workbook untouched', async ({ page }) => {
    await sheet.goto();
    await openViaChooser(page, OPEN, await lossyXlsx());
    await dialog(page).getByRole('button', { name: 'Cancel' }).click();
    await expect(dialog(page)).toBeHidden();
    await sheet.expectValue(0, 0, 'Product');
    expect(await lastOpened(page)).toBeUndefined();

    await openViaChooser(page, OPEN, await lossyXlsx());
    await expect(dialog(page)).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(dialog(page)).toBeHidden();
    await sheet.expectValue(0, 0, 'Product');
    expect(await lastOpened(page)).toBeUndefined();
  });

  test('S-FIO-18 "Import anyway" imports the file and reports the same loss to the host', async ({
    page,
  }) => {
    await sheet.goto();
    await openViaChooser(page, OPEN, await lossyXlsx());
    await dialog(page)
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();
    await expect(dialog(page)).toBeHidden();
    await sheet.expectValue(0, 0, 'Frozen header');
    await expect
      .poll(async () => (await lastOpened(page))?.loss.items.map((i) => i.id).sort())
      .toEqual(['xlsx.conditionalFormatting', 'xlsx.macros']);
    // (the file has two rules: the colour scale is kept as written, and the cellIs rule is applied, so it is not in the count)
    expect(
      (await lastOpened(page))?.loss.items.find((i) => i.id === 'xlsx.conditionalFormatting')?.count
    ).toBe(1);
  });

  test('S-FIO-19 a file that loses nothing opens without a dialog', async ({ page }) => {
    await sheet.goto();
    await openViaChooser(page, OPEN, fixture('generated-frozen.xlsx'));
    await sheet.expectValue(0, 0, 'Frozen header');
    await expect(dialog(page)).toHaveCount(0);
    expect((await lastOpened(page))!.loss.items).toEqual([]);
    await openViaChooser(page, OPEN, fixture('quoting.csv'));
    await expect.poll(async () => (await lastOpened(page))?.fileName).toBe('quoting.csv');
    await expect(dialog(page)).toHaveCount(0);
    expect((await lastOpened(page))!.loss).toEqual({ format: 'csv', items: [] });
  });

  test('S-FIO-20 a semicolon-delimited CSV asks first (it would import into one column), and accepting the detected delimiter imports it into columns with nothing lost', async ({
    page,
  }) => {
    await sheet.goto();
    await openViaChooser(page, OPEN, fixture('semicolon.csv'));
    await expect(dialog(page).getByTestId('import-loss-list').locator('li')).toHaveText([
      /semicolon-separated/,
    ]);
    // the person can still import it as it is: one column, and the report keeps saying so
    await dialog(page)
      .getByRole('button', { name: /^Import( anyway)?$/ })
      .click();
    await expect
      .poll(async () => (await lastOpened(page))?.loss.items.map((i) => i.id))
      .toEqual(['csv.delimiter']);
    await sheet.expectValue(0, 0, 'name;qty;price');

    // accepting the delimiter it found: columns, and the report that comes back is empty
    await openViaChooser(page, OPEN, fixture('semicolon.csv'));
    await dialog(page).getByRole('button', { name: 'Split at semicolons' }).click();
    await expect(dialog(page)).toHaveCount(0);
    await expect.poll(async () => (await lastOpened(page))?.loss.items).toEqual([]);
    await sheet.expectValue(0, 0, 'name');
    await sheet.expectValue(0, 1, 'qty');
    await sheet.expectValue(0, 2, 'price');
    await sheet.expectValue(1, 1, 10);

    // a tab-separated .csv offers tabs
    await openViaChooser(page, OPEN, fixture('tabs.tsv.csv'));
    await dialog(page).getByRole('button', { name: 'Split at tabs' }).click();
    await expect.poll(async () => (await lastOpened(page))?.loss.items).toEqual([]);
    await sheet.expectValue(0, 2, 'price');
    await sheet.expectValue(1, 2, 2.5);
  });

  test("S-FIO-21 importConfirmation 'never' imports without asking", async ({ page }) => {
    await sheet.goto('?importConfirmation=never');
    await openViaChooser(page, OPEN, await lossyXlsx());
    await sheet.expectValue(0, 0, 'Frozen header');
    await expect(dialog(page)).toHaveCount(0);
  });

  test('S-FIO-22 a host callback decides instead of the dialog (headless API)', async ({
    page,
  }) => {
    await sheet.goto('?importConfirmation=host-no');
    await openViaChooser(page, OPEN, await lossyXlsx());
    await expect
      .poll(() =>
        page.evaluate(
          () => (window as unknown as { __hostConfirmCalls?: number[] }).__hostConfirmCalls
        )
      )
      .toEqual([2]);
    await expect(dialog(page)).toHaveCount(0);
    await sheet.expectValue(0, 0, 'Product'); // the host said no

    await sheet.goto('?importConfirmation=host-yes');
    await openViaChooser(page, OPEN, await lossyXlsx());
    await sheet.expectValue(0, 0, 'Frozen header');
    await expect(dialog(page)).toHaveCount(0);
  });

  test('S-FIO-23 a report with kept parts groups "kept, not editable" apart from "will be lost"', async ({
    page,
  }) => {
    await sheet.goto('?importConfirmation=host-kept');
    await openViaChooser(page, OPEN, await lossyXlsx());
    await expect(dialog(page)).toBeVisible();
    await expect(dialog(page).getByText('Will be lost:')).toBeVisible();
    await expect(
      dialog(page).getByText('Kept, not editable (saved back unchanged):')
    ).toBeVisible();
    const lost = dialog(page).getByTestId('import-loss-list').locator('li');
    await expect(lost).toHaveCount(1);
    await expect(lost.filter({ hasText: 'macro' })).toHaveCount(1);
    const kept = dialog(page).getByTestId('import-loss-kept-list').locator('li');
    await expect(kept).toHaveCount(2);
    await expect(kept.filter({ hasText: 'conditional formatting' })).toHaveCount(1);
    await expect(kept.filter({ hasText: /3 × chart\(s\) — kept: stored unchanged/ })).toHaveCount(
      1
    );
    await dialog(page).getByRole('button', { name: 'Cancel' }).click();
    await expect(dialog(page)).toBeHidden();
    await sheet.expectValue(0, 0, 'Product'); // Cancel kept the open workbook
  });
});
