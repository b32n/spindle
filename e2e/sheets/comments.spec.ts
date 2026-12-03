import { test, expect, type Page } from '@playwright/test';
import path from 'node:path';
import { SheetsPage } from '../support/sheets';
import JSZip from 'jszip';
import {
  asUpload,
  captureDownload,
  collectAlerts,
  collectPageErrors,
  openViaChooser,
} from '../support/file-io';
import { dumpWorkbook } from '../support/sheets-dump';

// Notes and threaded comments of a file (S9): opening a workbook with a note and a threaded comment lists both in the comments panel (S-CMT-04),
// and the panel works without a mouse (S-CMT-05). Every assertion waits on the model or on the DOM state, never on timing.

const OPEN = 'Open file (.xlsx, .csv)';
const COMMENTS_XLSX = path.resolve(__dirname, '..', '..', 'fixtures', 'xlsx', 'comments.xlsx');

/** The threads of the active sheet: where each is, its state and its comments (author and text). */
const threads = (page: Page) =>
  page.evaluate(() => {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const wb = (window as any).__spindle.workbook;
    const sheet = wb.getSheet();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return sheet.comments.getThreads().map((t: any) => ({
      row: sheet.getRowIndex(t.anchor.rowId),
      col: sheet.getColIndex(t.anchor.colId),
      status: t.status,
      comments: t.comments.map((c: { authorName: string; body: string }) => [c.authorName, c.body]),
    }));
  });

test.describe('sheets: notes and threaded comments of a file', () => {
  test.describe.configure({ timeout: 120_000 });
  let sheet: SheetsPage;
  let pageErrors: string[];
  let alerts: string[];
  test.beforeEach(async ({ page }) => {
    pageErrors = collectPageErrors(page);
    alerts = collectAlerts(page);
    sheet = new SheetsPage(page);
    await sheet.goto();
    await openViaChooser(page, OPEN, COMMENTS_XLSX);
    // the lazy import of the reader can take long on a loaded machine: wait on the model
    await expect.poll(() => threads(page), { timeout: 60_000 }).toHaveLength(3);
  });
  test.afterEach(() => {
    expect(pageErrors, 'uncaught page errors').toEqual([]);
    expect(alerts, 'unexpected alert dialogs').toEqual([]);
  });

  test('S-CMT-04 a workbook with notes and a threaded comment opens, and the panel lists them all @smoke', async ({
    page,
  }) => {
    expect(await threads(page)).toEqual([
      {
        row: 1,
        col: 0,
        status: 'open',
        comments: [['Reviewer One', 'Plain note on the first region.']],
      },
      {
        row: 2,
        col: 1,
        status: 'open',
        comments: [['Reviewer Two', 'Second note, with <markup> & an ampersand.']],
      },
      {
        row: 3,
        col: 2,
        status: 'open',
        comments: [
          ['Reviewer One', 'Please confirm this figure.'],
          ['Reviewer Two', 'Confirmed.'],
        ],
      },
    ]);
    await sheet.toolbar('Comments').click();
    await page.getByRole('button', { name: 'All', exact: true }).click();
    const panel = page.getByRole('complementary', { name: 'Comments' });
    await expect(panel.getByRole('article')).toHaveCount(3);
    await expect(
      panel.getByRole('article', { name: /Comment thread on A2, 1 comment/ })
    ).toContainText('Plain note on the first region.');
    await expect(
      panel.getByRole('article', { name: /Comment thread on B3, 1 comment/ })
    ).toContainText('Second note, with <markup> & an ampersand.');
    const threaded = panel.getByRole('article', {
      name: /Comment thread on C4, 2 comments, started by Reviewer One/,
    });
    await expect(threaded).toContainText('Please confirm this figure.');
    await expect(threaded).toContainText('Confirmed.');
  });

  test('S-CMT-05 the panel lists and resolves a thread and closes by the keyboard, and the focus goes back to the grid', async ({
    page,
  }) => {
    // (the toolbar button can sit in the "More tools" menu at this width, so it is opened the way the other specs do; the panel is driven by keys)
    await sheet.toolbar('Comments').click();
    const panel = page.getByRole('complementary', { name: 'Comments' });
    await expect(panel).toBeVisible();
    const all = panel
      .getByRole('group', { name: 'Show comments of' })
      .getByRole('button', { name: 'All', exact: true });
    await all.focus();
    await page.keyboard.press('Enter');
    await expect(all).toHaveAttribute('aria-pressed', 'true');
    await expect(panel.getByRole('article')).toHaveCount(3);
    // resolve the threaded comment: its button is reached and pressed with the keyboard
    const threaded = panel.getByRole('article', { name: /C4, 2 comments/ });
    await threaded.getByRole('button', { name: 'Resolve thread' }).focus();
    await page.keyboard.press('Enter');
    await expect
      .poll(async () => (await threads(page)).map((t: { status: string }) => t.status))
      .toEqual(['open', 'open', 'resolved']);
    // (the "Open" filter no longer lists it)
    await expect(panel.getByRole('article')).toHaveCount(2);
    // Escape closes the panel and the grid has the keyboard again
    await panel.getByRole('button', { name: 'Close comments' }).focus();
    await page.keyboard.press('Escape');
    await expect(panel).toBeHidden();
    await expect.poll(() => page.evaluate(() => document.activeElement?.tagName)).toBe('CANVAS');
  });

  test('S-CMT-06 Download writes the threads as notes, and opening that file again lists them (a threaded comment as one note)', async ({
    page,
  }) => {
    const first = (await dumpWorkbook(page))[0].threads;
    expect(first.map((t) => t.cell)).toEqual(['A2', 'B3', 'C4']);
    await page.getByRole('button', { name: 'Download', exact: true }).click();
    const file = await captureDownload(page, () => page.getByText(/Microsoft Excel/).click());
    const zip = await JSZip.loadAsync(file.bytes);
    const notes = await zip.file('xl/comments1.xml')!.async('string');
    expect(notes).toContain('Plain note on the first region.');
    expect(notes).toContain('Confirmed.');
    expect(zip.file('xl/drawings/vmlDrawing1.vml')).not.toBeNull();
    await openViaChooser(
      page,
      OPEN,
      asUpload(file, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    );
    // the reopened workbook is the one the file holds: the threaded comment is one note with both comments in its text
    await expect
      .poll(async () => (await dumpWorkbook(page))[0].threads[2]?.comments, { timeout: 60_000 })
      .toEqual([
        ['Reviewer One', 'Reviewer One:\nPlease confirm this figure.\n\nReviewer Two:\nConfirmed.'],
      ]);
    const again = (await dumpWorkbook(page))[0].threads;
    expect(again.map((t) => [t.cell, t.status])).toEqual(first.map((t) => [t.cell, 'open']));
    expect(again.slice(0, 2)).toEqual(first.slice(0, 2));
  });
});
