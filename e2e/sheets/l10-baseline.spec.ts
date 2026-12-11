import { test, expect } from '@playwright/test';
import { SheetsPage } from '../support/sheets';
import { openViaChooser } from '../support/file-io';
import { buildXlsx } from '../support/xlsx-package';
import { installGapMeterOn, stopGapMeter } from '../support/gap-meter';

// Measurement only (not for merging): the longest gap of the page's thread while the 100,000-row file and a file of a million cells open on master, on the page's thread (the default) and in the
// worker of S20 (`?importWorker=1`).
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

async function wideXlsx(rows: number, cols: number): Promise<Buffer> {
  const names = Array.from({ length: cols }, (_, c) => String.fromCharCode(65 + c));
  const cells: Record<string, number | string> = {};
  names.forEach((n, c) => (cells[`${n}1`] = `c${c}`));
  for (let r = 1; r < rows; r++) names.forEach((n, c) => (cells[`${n}${r + 1}`] = r * c));
  return buildXlsx({ sheets: [{ name: 'Wide', cells }] });
}

for (const mode of ['', '?importWorker=1']) {
  for (const [label, make, probe] of [
    ['100,000 rows', () => bigXlsx(100_000), { row: 100_000, col: 0, value: 100_000 }],
    ['1,000,000 cells', () => wideXlsx(100_000, 10), { row: 99_999, col: 9, value: 99_999 * 9 }],
  ] as const) {
    test(`L10-BASE ${label} ${mode || 'page thread'}`, async ({ page }, info) => {
      test.setTimeout(400_000);
      await installGapMeterOn(page);
      const sheet = new SheetsPage(page);
      await sheet.goto(mode);
      await page.waitForLoadState('networkidle');
      await openViaChooser(page, OPEN, { name: 'big.xlsx', mimeType: 'application/octet-stream', buffer: await make() });
      await expect.poll(() => sheet.cellValue(probe.row, probe.col), { timeout: 350_000 }).toBe(probe.value);
      const gap = await stopGapMeter(page);
      console.log(`[L10-BASE] ${info.project.name} ${label} ${mode || 'page thread'}: longest gap ${gap.maxGapMs} ms at ${gap.atMs} ms of ${gap.durationMs} ms`);
    });
  }
}
