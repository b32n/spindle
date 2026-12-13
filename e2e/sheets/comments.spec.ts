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

const OPEN = 'Open file (.xlsx, .csv, .tsv)';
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

/** What has the keyboard focus: its name (label, title or text), the thread it is in and whether it is in the comments panel. */
const focused = (page: Page) =>
  page.evaluate(() => {
    const el = document.activeElement as HTMLElement | null;
    return {
      name:
        el?.getAttribute('aria-label') ??
        el?.getAttribute('title') ??
        el?.textContent?.trim() ??
        '',
      article: el?.closest('[role=article]')?.getAttribute('aria-label') ?? '',
      inPanel: el?.closest('[role=complementary]') != null,
    };
  });

/** Press `key` (Tab by default) until the focus is on what `test` accepts: the same presses a person makes, at most 60 of them. */
async function tabUntil(
  page: Page,
  test: (f: Awaited<ReturnType<typeof focused>>) => boolean,
  key = 'Tab'
): Promise<Awaited<ReturnType<typeof focused>>> {
  for (let i = 0; i < 60; i++) {
    await page.keyboard.press(key);
    const f = await focused(page);
    if (test(f)) return f;
  }
  throw new Error(`the keyboard focus never reached the control after 60 presses of ${key}`);
}

test.describe('sheets: notes and threaded comments of a file', () => {
  test.describe.configure({ timeout: 120_000 });
  // wide enough for the Comments button to be in the toolbar (below that it is in the "More tools" menu: see S-CMT-05 and sheets TODO)
  test.use({ viewport: { width: 1920, height: 1000 } });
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
    await sheet.toolbar(/^Comments \(Shift\+F2\)$/).click();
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

  test.describe('at 1,280 px (the Comments button is in the "More tools" menu, which Tab does not enter)', () => {
    test.use({ viewport: { width: 1280, height: 800 } });

    test('S-CMT-05 Shift+F2 on the grid opens the panel, which lists, resolves a thread and closes by the keyboard alone (Tab, Shift+Tab, Enter, Escape), and the grid has the focus again', async ({
      page,
    }) => {
      // the toolbar has no Comments button at this width: the shortcut is the way to the panel without a mouse
      await expect(
        page.getByRole('button', { name: 'Comments (Shift+F2)', exact: true })
      ).toHaveCount(0);
      await sheet.select(0, 0);
      await expect.poll(() => page.evaluate(() => document.activeElement?.tagName)).toBe('CANVAS');
      await page.keyboard.press('Shift+F2');
      const panel = page.getByRole('complementary', { name: 'Comments' });
      await expect(panel).toBeVisible();
      // opening it put the keyboard in it (here in the composer of the empty cell A1)
      expect((await focused(page)).inPanel).toBe(true);
      // back to the tab buttons and on to "All" with Shift+Tab, then Enter
      await tabUntil(page, (f) => f.name === 'All' && f.inPanel, 'Shift+Tab');
      await page.keyboard.press('Enter');
      await expect(
        panel
          .getByRole('group', { name: 'Show comments of' })
          .getByRole('button', { name: 'All', exact: true })
      ).toHaveAttribute('aria-pressed', 'true');
      await expect(panel.getByRole('article')).toHaveCount(3);
      // forward with Tab to the resolve button of the threaded comment, and press it
      const resolve = await tabUntil(
        page,
        (f) => f.name === 'Resolve thread' && /C4, 2 comments/.test(f.article)
      );
      expect(resolve.inPanel).toBe(true);
      await page.keyboard.press('Enter');
      await expect
        .poll(async () => (await threads(page)).map((t: { status: string }) => t.status))
        .toEqual(['open', 'open', 'resolved']);
      // (the "Open" filter no longer lists it)
      await expect(panel.getByRole('article')).toHaveCount(2);
      // Escape, from wherever the keyboard is in the panel, closes it (no unsent comment): the grid has the keyboard again
      await page.keyboard.press('Escape');
      await expect(panel).toBeHidden();
      await expect.poll(() => page.evaluate(() => document.activeElement?.tagName)).toBe('CANVAS');
    });
  });

  test('S-CMT-08 the Comments button of the toolbar is a tab stop (wide window): Enter opens the panel, which lists, resolves a thread and closes by the keyboard alone (Tab, Shift+Tab, Enter, Escape), and the grid has the focus again', async ({
    page,
  }) => {
    // the toolbar button is a tab stop of the toolbar (at this width it is not in the "More tools" menu)
    await expect(
      page.getByRole('button', { name: 'Comments (Shift+F2)', exact: true })
    ).toHaveCount(1);
    await tabUntil(page, (f) => f.name === 'Comments (Shift+F2)');
    await page.keyboard.press('Enter');
    const panel = page.getByRole('complementary', { name: 'Comments' });
    await expect(panel).toBeVisible();
    // opening it put the keyboard in it (here in the composer of the empty cell A1)
    expect((await focused(page)).inPanel).toBe(true);
    // back to the tab buttons and on to "All" with Shift+Tab, then Enter
    await tabUntil(page, (f) => f.name === 'All' && f.inPanel, 'Shift+Tab');
    await page.keyboard.press('Enter');
    await expect(
      panel
        .getByRole('group', { name: 'Show comments of' })
        .getByRole('button', { name: 'All', exact: true })
    ).toHaveAttribute('aria-pressed', 'true');
    await expect(panel.getByRole('article')).toHaveCount(3);
    // forward with Tab to the resolve button of the threaded comment, and press it
    const resolve = await tabUntil(
      page,
      (f) => f.name === 'Resolve thread' && /C4, 2 comments/.test(f.article)
    );
    expect(resolve.inPanel).toBe(true);
    await page.keyboard.press('Enter');
    await expect
      .poll(async () => (await threads(page)).map((t: { status: string }) => t.status))
      .toEqual(['open', 'open', 'resolved']);
    // (the "Open" filter no longer lists it)
    await expect(panel.getByRole('article')).toHaveCount(2);
    // Escape, from wherever the keyboard is in the panel, closes it (no unsent comment): the grid has the keyboard again
    await page.keyboard.press('Escape');
    await expect(panel).toBeHidden();
    await expect.poll(() => page.evaluate(() => document.activeElement?.tagName)).toBe('CANVAS');
  });

  test('S-CMT-06 Download writes the notes and the threaded comment with its reply, and opening that file again lists them the same', async ({
    page,
  }) => {
    const first = (await dumpWorkbook(page))[0].threads;
    expect(first.map((t) => t.cell)).toEqual(['A2', 'B3', 'C4']);
    await page.getByRole('button', { name: 'Download', exact: true }).click();
    const file = await captureDownload(page, () => page.getByText(/Microsoft Excel/).click());
    const zip = await JSZip.loadAsync(file.bytes);
    const notes = await zip.file('xl/comments1.xml')!.async('string');
    expect(notes).toContain('Plain note on the first region.');
    expect(zip.file('xl/drawings/vmlDrawing1.vml')).not.toBeNull();
    // the thread is a threaded comment with its reply and its person, and a placeholder note stands beside it for the programs that do not read them
    const threaded = await zip.file('xl/threadedComments/threadedComment1.xml')!.async('string');
    expect(threaded).toContain('Please confirm this figure.');
    expect(threaded).toContain('Confirmed.');
    expect(threaded).toMatch(/parentId="\{[0-9A-F-]{36}\}"/);
    expect(await zip.file('xl/persons/person.xml')!.async('string')).toContain('Reviewer Two');
    expect(notes).toMatch(/<author>tc=\{[0-9A-F-]{36}\}<\/author>/);
    await openViaChooser(
      page,
      OPEN,
      asUpload(file, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    );
    // the reopened workbook is the one the file holds: the thread is two comments again (it was one note holding both before S14)
    await expect
      .poll(async () => (await dumpWorkbook(page))[0].threads[2]?.comments, { timeout: 60_000 })
      .toEqual([
        ['Reviewer One', 'Please confirm this figure.'],
        ['Reviewer Two', 'Confirmed.'],
      ]);
    expect((await dumpWorkbook(page))[0].threads).toEqual(first);
  });

  test('S-CMT-07 Escape over an unsent comment keeps it and the panel and says so; the next Escape closes', async ({
    page,
  }) => {
    await tabUntil(page, (f) => f.name === 'Comments (Shift+F2)');
    await page.keyboard.press('Enter');
    const panel = page.getByRole('complementary', { name: 'Comments' });
    await expect(panel).toBeVisible();
    // the cell A1 (it has no thread) is selected: the panel offers its composer, and the person starts a comment in it
    await sheet.select(0, 0);
    const composer = panel.getByRole('textbox', { name: /Add a comment/ });
    await composer.click();
    await expect(composer).toBeFocused();
    await page.keyboard.type('half a thought');
    await page.keyboard.press('Escape');
    await expect(panel).toBeVisible();
    await expect(composer).toHaveValue('half a thought');
    await expect(panel.getByRole('status')).toContainText('unsent comment');
    // typing again takes the warning away; the next Escape says it again, and one after that closes
    await page.keyboard.type('!');
    await expect(panel.getByRole('status')).toHaveCount(0);
    await page.keyboard.press('Escape');
    await expect(panel.getByRole('status')).toContainText('unsent comment');
    await page.keyboard.press('Escape');
    await expect(panel).toBeHidden();
    await expect.poll(() => page.evaluate(() => document.activeElement?.tagName)).toBe('CANVAS');
    // an empty composer does not hold the panel: it opens again, empty, and one Escape closes it
    await sheet.toolbar(/^Comments \(Shift\+F2\)$/).click();
    await expect(panel).toBeVisible();
    await expect(composer).toHaveValue('');
    await expect(composer).toBeFocused();
    await page.keyboard.press('Escape');
    await expect(panel).toBeHidden();
  });
});
