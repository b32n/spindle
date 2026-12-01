import { test, expect, type Page } from '@playwright/test';
import { SheetsPage } from '../support/sheets';

// Defined names: the name manager adds a name and a formula that uses it evaluates (S-NAM-01), and the dialog works without a mouse (S-NAM-02).
// Every assertion waits on the model, not on timing.

const names = (page: Page) =>
  page.evaluate(() =>
    (window as any).__spindle.workbook.getDefinedNames().map((n: any) => `${n.name}=${n.refersTo}`)
  );
const value = (page: Page, row: number, col: number) =>
  page.evaluate(
    ([r, c]) => (window as any).__spindle.workbook.getCellCalculatedValue(undefined, r, c),
    [row, col]
  );

test.describe('sheets: defined names', () => {
  let sheet: SheetsPage;
  test.beforeEach(async ({ page }) => {
    sheet = new SheetsPage(page);
    await sheet.goto();
  });

  test('S-NAM-01 the name manager adds a name for the selection, and =Total+1 evaluates and follows the cell @smoke', async ({
    page,
  }) => {
    await sheet.enter(0, 0, '10');
    await sheet.select(0, 0);
    await sheet.toolbar('Name manager').click();
    const dialog = page.getByRole('dialog', { name: 'Name manager' });
    await expect(dialog).toBeVisible();
    // the selection is the reference a new name starts from
    await expect(dialog.getByTestId('name-refers-to')).toHaveValue(/^Sheet1!\$A\$1$/);
    await dialog.getByTestId('name-input').fill('Total');
    await dialog.getByTestId('name-save').click();
    await expect.poll(() => names(page)).toEqual(['Total=Sheet1!$A$1']);
    await expect(dialog.getByTestId('name-row')).toHaveCount(1);
    await dialog.getByTestId('name-close').click();
    await expect(dialog).toBeHidden();

    await sheet.enter(0, 1, '=Total+1');
    await expect.poll(() => value(page, 0, 1)).toBe(11);
    // the formula shows the name, and the name box shows it for the cell it names
    await expect.poll(() => sheet.cellFormula(0, 1)).toBe('=Total+1');
    await sheet.enter(0, 0, '20');
    await expect.poll(() => value(page, 0, 1)).toBe(21);
    await sheet.select(0, 0);
    await expect(sheet.nameBox).toHaveText('Total');
    await sheet.select(5, 5);
    await expect(sheet.nameBox).toHaveText('F6');

    // a name that is not valid is refused with a reason, and nothing changes
    await sheet.toolbar('Name manager').click();
    await expect(dialog.getByTestId('name-refers-to')).toHaveValue('Sheet1!$F$6'); // opens on the form for the selection
    await dialog.getByTestId('name-input').fill('A1');
    await dialog.getByTestId('name-refers-to').fill('Sheet1!$B$2');
    await dialog.getByTestId('name-save').click();
    await expect(dialog.getByTestId('name-error')).toContainText('cell reference');
    expect(await names(page)).toEqual(['Total=Sheet1!$A$1']);
    await dialog.getByTestId('name-cancel').click();
    await dialog.getByTestId('name-close').click();
  });

  test('S-NAM-02 the name manager works from the keyboard: focus lands in the form, Enter saves, the list takes arrows and Delete, Escape closes', async ({
    page,
  }) => {
    await sheet.select(1, 1);
    await sheet.toolbar('Name manager').click();
    const dialog = page.getByRole('dialog', { name: 'Name manager' });
    await expect(dialog.getByTestId('name-input')).toBeFocused();
    await page.keyboard.type('Rate');
    await page.keyboard.press('Tab'); // scope
    await page.keyboard.press('Tab'); // refers to
    await expect(dialog.getByTestId('name-refers-to')).toBeFocused();
    await page.keyboard.press('ControlOrMeta+A');
    await page.keyboard.type('0.5');
    await page.keyboard.press('Enter');
    await expect.poll(() => names(page)).toEqual(['Rate=0.5']);

    // the list has the focus again: a second name by the New button, saved with Enter
    await expect(dialog.getByTestId('name-manager-list')).toBeFocused();
    await dialog.getByTestId('name-new').focus();
    await page.keyboard.press('Enter');
    await expect(dialog.getByTestId('name-input')).toBeFocused();
    await page.keyboard.type('Base');
    await page.keyboard.press('Tab');
    await page.keyboard.press('Tab');
    await page.keyboard.press('ControlOrMeta+A');
    await page.keyboard.type('Sheet1!$B$2');
    await page.keyboard.press('Enter');
    await expect.poll(() => names(page)).toEqual(['Base=Sheet1!$B$2', 'Rate=0.5']);

    // arrows move the selection, Enter edits the selected name, Escape leaves the form, Delete deletes
    const list = dialog.getByTestId('name-manager-list');
    await expect(list).toBeFocused();
    await expect(dialog.locator('[role=option][aria-selected=true]')).toHaveAttribute(
      'data-name',
      'Base'
    );
    await page.keyboard.press('ArrowDown');
    await expect(dialog.locator('[role=option][aria-selected=true]')).toHaveAttribute(
      'data-name',
      'Rate'
    );
    await page.keyboard.press('Enter');
    await expect(dialog.getByTestId('name-input')).toHaveValue('Rate');
    await page.keyboard.press('Escape');
    await expect(dialog).toBeVisible();
    await expect(dialog.getByTestId('name-input')).toBeHidden();
    await expect(list).toBeFocused();
    await page.keyboard.press('Delete');
    await expect.poll(() => names(page)).toEqual(['Base=Sheet1!$B$2']);
    // the grid behind did not see Delete (it would have cleared the selected cell) or Escape
    await page.keyboard.press('Escape');
    await expect(dialog).toBeHidden();
    expect(await names(page)).toEqual(['Base=Sheet1!$B$2']);
  });

  test('S-NAM-03 Ctrl+F3 opens the name manager for the selection, Escape closes it, and the grid has the keyboard again', async ({
    page,
  }) => {
    await sheet.select(2, 2);
    await page.keyboard.press('ControlOrMeta+F3');
    const dialog = page.getByRole('dialog', { name: 'Name manager' });
    await expect(dialog).toBeVisible();
    await expect(dialog.getByTestId('name-refers-to')).toHaveValue('Sheet1!$C$3');
    await expect(dialog.getByTestId('name-input')).toBeFocused();
    await page.keyboard.press('Escape'); // leaves the form
    await expect(dialog.getByTestId('name-manager-list')).toBeFocused();
    await page.keyboard.press('Escape'); // closes the dialog
    await expect(dialog).toBeHidden();
    // the focus is not stranded behind the dialog: it is on the grid again (wait for it, not for a time), so a key typed now
    // starts an edit of the selected cell, and Enter commits it
    await expect(sheet.canvas).toBeFocused();
    await page.keyboard.type('7');
    await page.keyboard.press('Enter');
    await expect.poll(() => value(page, 2, 2)).toBe(7);
    // and the dialog opens again from the keyboard, with nothing left of the first time
    await page.keyboard.press('ControlOrMeta+F3');
    await expect(dialog).toBeVisible();
    await expect(dialog.getByTestId('name-refers-to')).toHaveValue('Sheet1!$C$4'); // Enter moved the selection down
    await page.keyboard.press('Escape');
    await expect(dialog.getByTestId('name-manager-list')).toBeFocused();
    await page.keyboard.press('Escape');
    await expect(dialog).toBeHidden();
  });

  // The grid takes the canvas focus back in a frame after an edit commit: a fast Enter, Ctrl+F3 and Escape must still close the dialog (it hears
  // Escape at the document, wherever the focus is). (A change of the active cell by an arrow key does not show it in Chrome, with the old dialog too.)
  test('S-NAM-04 Escape closes the dialog wherever the focus is: Enter after an edit, Ctrl+F3 and Escape sent at once, 30 times', async ({
    page,
  }) => {
    test.slow(); // (150 key presses: about 12 s with a 30 ms delay on every call, three times the time limit is room for a loaded box)
    await sheet.select(0, 0);
    const dialog = page.getByRole('dialog', { name: 'Name manager' });
    for (let i = 0; i < 30; i++) {
      await page.keyboard.type('1'); // starts an edit of the selected cell
      await page.keyboard.press('Enter'); // commits it: the grid focuses its canvas in the next frame
      await page.keyboard.press('ControlOrMeta+F3');
      await page.keyboard.press('Escape'); // leaves the form
      await page.keyboard.press('Escape'); // closes the dialog
      await expect(dialog).toBeHidden();
      await expect(sheet.canvas).toBeFocused(); // (the grid has the focus back before the next key: WebKit gives it a moment later, as in S-NAM-03)
    }
    expect(await names(page)).toEqual([]);
  });

  test('S-NAM-07 DIAGNOSTIC (temporary)', async ({ page }) => {
    await sheet.select(0, 0);
    const dialog = page.getByRole('dialog', { name: 'Name manager' });
    for (let i = 0; i < 30; i++) {
      await page.keyboard.type('1');
      await page.keyboard.press('Enter');
      await page.keyboard.press('ControlOrMeta+F3');
      await expect(dialog).toBeVisible();
      await dialog.getByTestId('name-cancel').click();
      await dialog.getByTestId('name-close').click();
      await expect(dialog).toBeHidden();
      await expect(sheet.canvas).toBeFocused();
    }
    await expect
      .poll(() =>
        page.evaluate(() =>
          Array.from({ length: 30 }, (_, r) =>
            (window as any).__spindle.workbook.getCellCalculatedValue(undefined, r, 0)
          )
        )
      )
      .toEqual(Array.from({ length: 30 }, () => 1));
  });
});
