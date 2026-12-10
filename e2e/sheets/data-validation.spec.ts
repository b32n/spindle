import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { test, expect } from '@playwright/test';
import { SheetsPage } from '../support/sheets';
import { collectPageErrors, openViaChooser } from '../support/file-io';

// Data validation (S18): a workbook with validation rules is opened; the list of a cell offers its options, a value is picked from it, and an entry that is not in the list is stopped with the message of the file. The file is
// `fixtures/xlsx/dv-rules.xlsx` (hand-authored from the schema, not saved by Excel): column A is a list typed in ("Yes,No,Maybe") with a prompt and a stop alert that says "Pick Yes, No or Maybe.".

const OPEN = 'Open file (.xlsx, .csv)';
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
});
