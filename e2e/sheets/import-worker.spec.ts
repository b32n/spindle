import { test, expect, type Page } from '@playwright/test';
import { SheetsPage } from '../support/sheets';
import { collectPageErrors, openViaChooser } from '../support/file-io';
import { buildXlsx } from '../support/xlsx-package';

// ---------------------------------------------------------------------------
// S20: an .xlsx read in a Web Worker (`?importWorker=1`, the sheets demo's opt-in). The page shows where the open is (a polite status with the words and a Cancel
// button), takes a click and a key while the worker has the file, Cancel leaves the workbook as it was, and a worker that cannot start falls back to reading on the page's
// thread. The 100,000-row file is the size of the plan's scenario; its cells are numbers (the helper that builds the package keeps a list of the distinct texts).
// Deterministic: a wrapper installed before the page loads holds back the worker's messages after the first chunk until the test lets them go, so "while the worker
// is reading" is a state the test is in, not a moment it hopes to catch. Nothing here depends on how fast the box is. For the same reason S-IMP-01 does not measure
// main-thread responsiveness (the page is idle while the messages are held): it proves the progress UI, Cancel and the editor's state. The plan's L10 (longest
// main-thread task <= 200 ms) is not met by the worker alone: documentation/sheets/TODO.md, L10-IMPORT-MAIN-THREAD.
// ---------------------------------------------------------------------------

const ROWS = 100_000;
const OPEN = 'Open file (.xlsx, .csv)';

async function bigXlsx(rows: number): Promise<Buffer> {
  const cells: Record<string, number | string> = { A1: 'id', B1: 'qty', C1: 'price' };
  for (let r = 2; r <= rows + 1; r++) {
    cells[`A${r}`] = r - 1;
    cells[`B${r}`] = (r - 1) % 97;
    cells[`C${r}`] = ((r - 1) * 7) % 1000;
  }
  return buildXlsx({ sheets: [{ name: 'Big', cells }] });
}

/**
 * Before the page's scripts: count the workers the page makes, and let a test hold back what they say (after the first `cells` message) and release it.
 * `fail` makes the constructor throw, as a browser without module workers or a blocked script would.
 */
async function installGate(page: Page, fail = false): Promise<void> {
  await page.addInitScript((failWorkers: boolean) => {
    const Native = window.Worker;
    const gate = { made: 0, armed: false, passed: 0, held: [] as Array<() => void> };
    (window as unknown as { __gate: typeof gate & Record<string, unknown> }).__gate = Object.assign(
      gate,
      {
        arm: () => {
          gate.armed = true;
        },
        release: () => {
          gate.armed = false;
          for (const deliver of gate.held.splice(0)) deliver();
        },
      }
    );
    window.Worker = class extends Native {
      constructor(url: string | URL, options?: WorkerOptions) {
        if (failWorkers) throw new Error('Worker is not available');
        super(url, options);
        gate.made++;
        let handler: ((e: MessageEvent) => void) | null = null;
        Object.defineProperty(this, 'onmessage', {
          get: () => handler,
          set: (fn) => (handler = fn),
        });
        this.addEventListener('message', (e) => {
          const deliver = (): void => handler?.(e);
          const isCells = (e.data as { type?: string })?.type === 'cells';
          if (gate.armed && (gate.held.length > 0 || (isCells && gate.passed++ > 0)))
            gate.held.push(deliver);
          else deliver();
        });
      }
    } as typeof Worker;
  }, fail);
}

const gateCall = (page: Page, what: 'arm' | 'release'): Promise<void> =>
  page.evaluate(
    (w) => (window as unknown as { __gate: Record<string, () => void> }).__gate[w](),
    what
  );
const made = (page: Page): Promise<number> =>
  page.evaluate(() => (window as unknown as { __gate: { made: number } }).__gate.made);

test.describe('sheets: an .xlsx read in a worker (S20)', () => {
  test('S-IMP-01 the 100,000-row file shows its progress and a Cancel button while the worker holds it, the editor takes a click and a key meanwhile, and the data is there when it is done', async ({
    page,
  }) => {
    const errors = collectPageErrors(page);
    await installGate(page);
    const sheet = new SheetsPage(page);
    await sheet.goto('?importWorker=1');
    await gateCall(page, 'arm');
    await openViaChooser(page, OPEN, {
      name: 'big.xlsx',
      mimeType: 'application/octet-stream',
      buffer: await bigXlsx(ROWS),
    });

    const status = page.getByTestId('import-progress');
    const text = page.getByTestId('import-progress-text');
    await expect(page.getByTestId('import-progress-cancel')).toBeVisible({ timeout: 60_000 });
    await expect(text).toHaveText(/^Opening big\.xlsx(: [\d,]+ cells read|…)$/, {
      timeout: 60_000,
    });
    // accessible: a polite status, a labelled button
    await expect(status).toHaveAttribute('role', 'status');
    await expect(status).toHaveAttribute('aria-live', 'polite');
    await expect(page.getByTestId('import-progress-cancel')).toHaveText('Cancel');
    expect(await made(page)).toBe(1);

    // the worker holds the file (its messages are held, so the page is idle: this is the editor's state, not a timing): a click selects a cell, a key moves the selection
    await sheet.clickCell(4, 2);
    await expect(sheet.canvas).toHaveAttribute('data-active-cell', 'C5');
    await page.keyboard.press('ArrowDown');
    await expect(sheet.canvas).toHaveAttribute('data-active-cell', 'C6');
    await expect(text).toHaveText(/^Opening big\.xlsx/);

    await gateCall(page, 'release');
    await expect.poll(() => sheet.cellValue(ROWS, 0), { timeout: 120_000 }).toBe(ROWS);
    expect(await sheet.cellValue(ROWS, 1)).toBe(ROWS % 97);
    expect(await sheet.cellValue(0, 0)).toBe('id');
    await expect(page.getByTestId('import-progress-cancel')).toHaveCount(0);
    await expect(text).toHaveCount(0);
    expect(errors, 'uncaught page errors').toEqual([]);
  });

  test('S-IMP-02 Cancel stops the open: the workbook is as it was, the notice says so and can be dismissed, and a new open works', async ({
    page,
  }) => {
    const errors = collectPageErrors(page);
    await installGate(page);
    const sheet = new SheetsPage(page);
    await sheet.goto('?importWorker=1');
    await sheet.select(0, 0);
    await sheet.type('mine');
    await expect.poll(() => sheet.cellValue(0, 0)).toBe('mine');
    await gateCall(page, 'arm');
    await openViaChooser(page, OPEN, {
      name: 'big.xlsx',
      mimeType: 'application/octet-stream',
      buffer: await bigXlsx(20_000),
    });
    // (once cells have been read the notice's button is the one it stays until the read ends: nothing replaces it under the click)
    await expect(page.getByTestId('import-progress-text')).toHaveText(/cells read$/, {
      timeout: 60_000,
    });
    await page.getByTestId('import-progress-cancel').click();
    await expect(page.getByTestId('import-progress-text')).toHaveText(
      'Opening big.xlsx was cancelled. The workbook is unchanged.'
    );
    await gateCall(page, 'release');
    expect(await sheet.cellValue(0, 0)).toBe('mine');
    expect(await sheet.cellValue(5, 0)).toBeNull();
    await page.getByTestId('import-progress-dismiss').click();
    await expect(page.getByTestId('import-progress-text')).toHaveCount(0);
    // the next open is not blocked by the one that was cancelled
    await openViaChooser(page, OPEN, {
      name: 'small.xlsx',
      mimeType: 'application/octet-stream',
      buffer: await bigXlsx(50),
    });
    await expect.poll(() => sheet.cellValue(50, 0), { timeout: 60_000 }).toBe(50);
    expect(await sheet.cellValue(0, 0)).toBe('id');
    expect(errors, 'uncaught page errors').toEqual([]);
  });

  test('S-IMP-03 a page that cannot make a worker reads the file on its own thread, with the same data', async ({
    page,
  }) => {
    const errors = collectPageErrors(page);
    await installGate(page, true);
    const sheet = new SheetsPage(page);
    await sheet.goto('?importWorker=1');
    await openViaChooser(page, OPEN, {
      name: 'small.xlsx',
      mimeType: 'application/octet-stream',
      buffer: await bigXlsx(300),
    });
    await expect.poll(() => sheet.cellValue(300, 0), { timeout: 60_000 }).toBe(300);
    expect(await sheet.cellValue(300, 1)).toBe(300 % 97);
    expect(errors, 'uncaught page errors').toEqual([]);
  });

  test("S-IMP-04 without ?importWorker no worker is made: the file is read on the page's thread as before", async ({
    page,
  }) => {
    await installGate(page);
    const sheet = new SheetsPage(page);
    await sheet.goto();
    await openViaChooser(page, OPEN, {
      name: 'small.xlsx',
      mimeType: 'application/octet-stream',
      buffer: await bigXlsx(300),
    });
    await expect.poll(() => sheet.cellValue(300, 0), { timeout: 60_000 }).toBe(300);
    expect(await made(page)).toBe(0);
  });
});
