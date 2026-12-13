import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { test, expect } from '@playwright/test';
import { SheetsPage, MOD } from '../support/sheets';
import { collectPageErrors, openViaChooser } from '../support/file-io';

// Data validation (S18): a workbook with validation rules is opened; the list of a cell offers its options, a value is picked from it, and an entry that is not in the list is stopped with the message of the file. The file is
// `fixtures/xlsx/dv-rules.xlsx` (hand-authored from the schema, not saved by Excel): column A is a list typed in ("Yes,No,Maybe") with a prompt and a stop alert that says "Pick Yes, No or Maybe.".

const OPEN = 'Open file (.xlsx, .csv, .tsv)';
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const FILE = path.resolve(__dirname, '../../fixtures/xlsx/dv-rules.xlsx');

test.describe('sheets: data validation', () => {
  let sheet: SheetsPage;
  let errors: string[];

  test.beforeEach(async ({ page }) => {
    await page.route(/fonts\.b32n\.io/, (r) => r.abort());
    errors = collectPageErrors(page);
    sheet = new SheetsPage(page);
    await sheet.goto();
    await openViaChooser(page, OPEN, {
      name: 'dv-rules.xlsx',
      mimeType: XLSX_MIME,
      buffer: await readFile(FILE),
    });
    // (wait on the model: the workbook of the file replaced the demo's)
    await expect.poll(() => sheet.cellValue(0, 0)).toBe('Typed list');
  });

  test.afterEach(() => {
    expect(errors).toEqual([]);
  });

  test('S-DV-01 a list validation shows its options in a dropdown, and an entry that is not in the list is stopped with the message of the file @smoke', async ({
    page,
  }) => {
    // the dropdown: a button on the cell, a listbox of the options as text
    await sheet.select(1, 0);
    await page.getByRole('button', { name: 'Show the list of values for A2' }).click();
    const list = page.getByRole('listbox', { name: 'Values for A2' });
    await expect(list.getByRole('option')).toHaveText(['Yes', 'No', 'Maybe']);
    // (the list has the focus: the keys below are its own)
    await expect(list).toBeFocused();
    // a value is picked with the keyboard: the cell is given it, and the list closes
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('Enter');
    await expect(list).toHaveCount(0);
    await sheet.expectValue(1, 0, 'No');

    // an entry that is not in the list is stopped with the message and the title of the rule, and is not written
    await sheet.select(2, 0);
    // (not `sheet.type`: it waits for the grid to have the focus after Enter, and the question has it)
    await page.keyboard.type('Perhaps');
    await page.keyboard.press('Enter');
    const alert = page.getByRole('alertdialog');
    await expect(alert).toBeVisible();
    await expect(alert).toContainText('Not in the list');
    await expect(alert).toContainText('Pick Yes, No or Maybe.');
    await alert.getByRole('button', { name: 'Cancel' }).click();
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(2, 0, null);

    // an entry that is in the list is written as it is (no question)
    await sheet.enter(2, 0, 'Maybe');
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(2, 0, 'Maybe');
  });

  test('S-DV-02 the list is operated from the keyboard (Alt and the down arrow, type-ahead, Enter, Escape) and the grid keeps the focus; a prompt shows under the cell', async ({
    page,
  }) => {
    await sheet.select(3, 0);
    // the prompt of the rule is shown as text for the selected cell
    await expect(page.getByTestId('dv-prompt')).toContainText('Pick one of the three.');
    await page.keyboard.press('Alt+ArrowDown');
    const list = page.getByRole('listbox', { name: 'Values for A4' });
    await expect(list).toBeFocused();
    await page.keyboard.type('m');
    await expect(list.getByRole('option', { selected: true })).toHaveText('Maybe');
    // Escape closes it without choosing, and the grid has the focus again: the arrow keys move the selection
    await page.keyboard.press('Escape');
    await expect(list).toHaveCount(0);
    await sheet.expectValue(3, 0, null);
    await page.keyboard.press('ArrowDown');
    await expect.poll(() => sheet.selectionLabel()).toBe('A5');
    // opened again and chosen with Enter
    await page.keyboard.press('ArrowUp');
    await page.keyboard.press('Alt+ArrowDown');
    await expect(list).toBeFocused();
    await page.keyboard.type('y');
    await page.keyboard.press('Enter');
    await sheet.expectValue(3, 0, 'Yes');
  });

  // The other columns of the file, used below: E whole 1..10 (stop, "Enter a whole number from 1 to 10."), F decimal >= 0.5 (warning, "Under 0.5: continue?"), G date after 2024-01-01 (information), H time before 12:00 (stop). The question is judged by the real editor: the editor stays open on the cell until it is answered.
  const COL = { whole: 4, decimal: 5, date: 6, time: 7 } as const;
  const alertOf = (page: import('@playwright/test').Page) => page.getByRole('alertdialog');
  // (the in-cell editor is the one text field that is not the formula bar)
  const editorOf = (page: import('@playwright/test').Page) =>
    page.getByTestId('sheet-zoom-layer').getByRole('textbox');

  test('S-DV-03 a warning rule asks Yes, No or Cancel: No keeps the editor on the entry, Yes writes it', async ({
    page,
  }) => {
    await sheet.select(1, COL.decimal);
    await page.keyboard.type('0.2');
    await page.keyboard.press('Enter');
    const alert = alertOf(page);
    await expect(alert).toBeVisible();
    await expect(alert).toHaveAttribute('data-style', 'warning');
    await expect(alert).toContainText('Check');
    await expect(alert).toContainText('Under 0.5: continue?');
    await expect(alert.getByRole('button')).toHaveText(['No', 'Yes', 'Cancel']);
    // No: nothing is written, and the editor is still open on the entry
    await alert.getByRole('button', { name: 'No' }).click();
    await expect(alert).toHaveCount(0);
    await expect(editorOf(page)).toHaveValue('0.2');
    await sheet.expectValue(1, COL.decimal, null);
    // asked again, Yes writes it and closes the editor
    await editorOf(page).press('Enter');
    await expect(alert).toBeVisible();
    await alert.getByRole('button', { name: 'Yes' }).click();
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(1, COL.decimal, 0.2);
    await expect(editorOf(page)).toHaveCount(0);
  });

  test('S-DV-04 an information rule asks OK or Cancel: OK writes the entry, Cancel gives it up', async ({
    page,
  }) => {
    await sheet.select(1, COL.date);
    await page.keyboard.type('2023-06-01');
    await page.keyboard.press('Enter');
    const alert = alertOf(page);
    await expect(alert).toBeVisible();
    await expect(alert).toHaveAttribute('data-style', 'information');
    await expect(alert).toContainText('Before 2024: fine.');
    await expect(alert.getByRole('button')).toHaveText(['OK', 'Cancel']);
    await alert.getByRole('button', { name: 'OK' }).click();
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(1, COL.date, 45078);
    await expect(editorOf(page)).toHaveCount(0);

    await sheet.select(2, COL.date);
    await page.keyboard.type('2023-06-01');
    await page.keyboard.press('Enter');
    await expect(alert).toBeVisible();
    await alert.getByRole('button', { name: 'Cancel' }).click();
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(2, COL.date, null);
    await expect(editorOf(page)).toHaveCount(0);
    // a date the rule allows is written with no question
    await sheet.enter(2, COL.date, '2024-06-01');
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(2, COL.date, 45444);
  });

  test('S-DV-05 a stop rule asks Retry or Cancel: Retry keeps the editor on the entry to be changed', async ({
    page,
  }) => {
    await sheet.select(1, COL.whole);
    await page.keyboard.type('11');
    await page.keyboard.press('Enter');
    const alert = alertOf(page);
    await expect(alert).toBeVisible();
    await expect(alert).toHaveAttribute('data-style', 'stop');
    await expect(alert).toContainText('Enter a whole number from 1 to 10.');
    await expect(alert.getByRole('button')).toHaveText(['Retry', 'Cancel']);
    await alert.getByRole('button', { name: 'Retry' }).click();
    await expect(alert).toHaveCount(0);
    await expect(editorOf(page)).toHaveValue('11');
    await sheet.expectValue(1, COL.whole, null);
    // the entry is changed to one the rule allows, and written with no question
    await editorOf(page).fill('5');
    await editorOf(page).press('Enter');
    await sheet.expectValue(1, COL.whole, 5);
    await expect(alert).toHaveCount(0);
    await expect(editorOf(page)).toHaveCount(0);
  });

  test('S-DV-06 a time typed under a time rule is stored as a day fraction, and what is not a time or is out of the rule is stopped', async ({
    page,
  }) => {
    await sheet.enter(1, COL.time, '9:00');
    await sheet.expectValue(1, COL.time, 0.375);
    await expect
      .poll(() =>
        page.evaluate(() => (window as any).__spindle.workbook.getCell(undefined, 1, 7)?.value)
      )
      .toBe(0.375);
    // (the cell shows a time, not a bare fraction)
    await expect
      .poll(() =>
        page.evaluate(() => {
          const wb = (window as any).__spindle.workbook;
          const id = wb.getCell(undefined, 1, 7)?.formatId;
          return id ? wb.getFormatPool().get(id)?.type : null;
        })
      )
      .toBe('time');
    const alert = alertOf(page);
    for (const [row, text] of [
      [2, '17:00'],
      [3, '25:00'],
      [4, '10:00 PM'],
    ] as const) {
      await sheet.select(row, COL.time);
      await page.keyboard.type(text);
      await page.keyboard.press('Enter');
      await expect(alert).toBeVisible();
      await alert.getByRole('button', { name: 'Cancel' }).click();
      await expect(alert).toHaveCount(0);
      await sheet.expectValue(row, COL.time, null);
    }
    // a time before noon typed with a meridiem is written as a fraction too
    await sheet.enter(2, COL.time, '10:30:15 am');
    await sheet.expectValue(2, COL.time, 37_815 / 86_400);
  });

  test('S-DV-07 a pasted table is judged cell by cell: what a stop rule does not allow is not pasted and is told, the rest is pasted', async ({
    page,
    browserName,
  }) => {
    test.skip(browserName !== 'chromium', 'clipboard-read/write permissions are Chromium-only');
    await page.evaluate(() => navigator.clipboard.writeText('3\t0.1\n99\t0.9'));
    await sheet.select(1, COL.whole);
    await page.keyboard.press(`${MOD}+v`);
    // E2 is allowed; E3 (99) is stopped by its rule and left as it was; F2 breaks a warning rule and is pasted (a paste cannot ask); F3 is allowed
    await sheet.expectValue(1, COL.whole, 3);
    await sheet.expectValue(1, COL.decimal, 0.1);
    await sheet.expectValue(2, COL.decimal, 0.9);
    await sheet.expectValue(2, COL.whole, null);
    const notice = page.getByTestId('dv-notice');
    await expect(notice).toContainText('1 value was not pasted');
    await expect(notice).toContainText('Enter a whole number from 1 to 10.');
    await expect(notice).toContainText(
      '1 pasted value does not match the data validation of the cells'
    );
    await expect(alertOf(page)).toHaveCount(0);
  });

  test('S-DV-08 an entry from the formula bar is judged: Cancel restores the bar to the cell and Yes writes the entry', async ({
    page,
  }) => {
    await sheet.select(1, COL.whole);
    await sheet.formulaInput.fill('99');
    await sheet.formulaInput.press('Enter');
    const alert = alertOf(page);
    await expect(alert).toBeVisible();
    await expect(alert).toHaveAttribute('data-style', 'stop');
    await alert.getByRole('button', { name: 'Cancel' }).click();
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(1, COL.whole, null);
    // the bar shows what the cell holds, not the entry that was refused
    await expect(sheet.formulaInput).toHaveValue('');
    // an entry the rule allows is written
    await sheet.formulaInput.fill('5');
    await sheet.formulaInput.press('Enter');
    await sheet.expectValue(1, COL.whole, 5);
    await expect(alert).toHaveCount(0);

    await sheet.select(1, COL.decimal);
    await sheet.formulaInput.fill('0.2');
    await sheet.formulaInput.press('Enter');
    await expect(alert).toHaveAttribute('data-style', 'warning');
    await alert.getByRole('button', { name: 'Yes' }).click();
    await expect(alert).toHaveCount(0);
    await sheet.expectValue(1, COL.decimal, 0.2);
    await expect(sheet.formulaInput).toHaveValue('0.2');
  });
});
