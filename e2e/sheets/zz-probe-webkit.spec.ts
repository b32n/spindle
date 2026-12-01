import { test, type Page } from '@playwright/test';
import { SheetsPage } from '../support/sheets';

// DO NOT MERGE: diagnostic probe for lost typed values (WebKit). Never fails; logs per-iteration state and a summary line.
const N = 30;
const REPEATS = 5;
type Variant = 'V1' | 'V2' | 'V3' | 'V4';

const describeState = (page: Page, row: number) =>
  page.evaluate((r) => {
    const el = document.activeElement as HTMLElement | null;
    const wb = (window as any).__spindle.workbook;
    return {
      nameBox: document.querySelector('[data-testid="name-box"]')?.textContent ?? null,
      active: el
        ? `${el.tagName.toLowerCase()}#${el.id}[${el.getAttribute('data-testid') ?? ''}|${el.getAttribute('role') ?? ''}]`
        : 'none',
      dialog: !!document.querySelector('[role="dialog"]'),
      cell: wb.getCell(undefined, r, 0)?.value ?? null,
    };
  }, row);

for (let rep = 1; rep <= REPEATS; rep++) {
  for (const variant of ['V1', 'V2', 'V3', 'V4'] as Variant[]) {
    test(`probe ${variant} r${rep}`, async ({ page, browserName }) => {
      test.slow();
      test.setTimeout(300_000);
      const sheet = new SheetsPage(page);
      await sheet.goto();
      if (variant === 'V4' && (await sheet.toolbar('Name manager').count()) === 0) {
        test
          .info()
          .annotations.push({
            type: 'probe',
            description: `${browserName} ${variant} r${rep}: skipped (no Names button)`,
          });
        return;
      }
      await sheet.select(0, 0);
      const dialog = page.getByRole('dialog', { name: 'Name manager' });
      const log: string[] = [];
      for (let i = 0; i < N; i++) {
        await page.keyboard.type('1');
        await page.keyboard.press('Enter');
        if (variant === 'V1') {
          await page.keyboard.press('ControlOrMeta+F3');
          await page.keyboard.press('Escape');
          await page.keyboard.press('Escape');
          await dialog
            .waitFor({ state: 'hidden', timeout: 3000 })
            .catch(() => log.push(`i${i}: dialog still open`));
          await page
            .waitForFunction(
              () => document.activeElement?.getAttribute('data-testid') === 'sheet-canvas',
              null,
              { timeout: 3000 }
            )
            .catch(() => log.push(`i${i}: canvas not focused`));
        } else if (variant === 'V2') {
          await page.keyboard.press('F9');
          await page.keyboard.press('Escape');
          await page.keyboard.press('Escape');
          await page
            .waitForFunction(
              () => document.activeElement?.getAttribute('data-testid') === 'sheet-canvas',
              null,
              { timeout: 3000 }
            )
            .catch(() => log.push(`i${i}: canvas not focused`));
        } else if (variant === 'V4') {
          await sheet.toolbar('Name manager').click();
          await dialog
            .waitFor({ state: 'visible', timeout: 3000 })
            .catch(() => log.push(`i${i}: dialog not shown`));
          await dialog
            .getByTestId('name-close')
            .click({ timeout: 3000 })
            .catch(() => log.push(`i${i}: close failed`));
          await dialog
            .waitFor({ state: 'hidden', timeout: 3000 })
            .catch(() => log.push(`i${i}: dialog still open`));
        }
        const s = await describeState(page, i);
        log.push(
          `i${i}: sel=${s.nameBox} active=${s.active} dialog=${s.dialog} cell(A${i + 1})=${JSON.stringify(s.cell)}`
        );
      }
      // let any pending commit settle, then count
      await page.waitForTimeout(500);
      const values: unknown[] = await page.evaluate((n) => {
        const wb = (window as any).__spindle.workbook;
        return Array.from({ length: n }, (_, r) => wb.getCell(undefined, r, 0)?.value ?? null);
      }, N);
      const filled = values.filter((v) => v === 1 || v === '1').length;
      const summary = `PROBE-SUMMARY ${browserName} ${variant} r${rep}: iterations=${N} lost=${N - filled} filled=${filled} first-missing=${values.findIndex((v) => !(v === 1 || v === '1'))}`;
      console.log(log.join('\n'));
      console.log(summary);
      console.log(`::notice::${summary}`);
      test.info().annotations.push({ type: 'probe', description: summary });
      await test
        .info()
        .attach('probe-log', { body: log.join('\n') + '\n' + summary, contentType: 'text/plain' });
    });
  }
}
