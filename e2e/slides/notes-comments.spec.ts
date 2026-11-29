import path from 'node:path';
import { test, expect, type Page } from '@playwright/test';
import { SlidesPage } from '../support/slides';
import { asUpload, captureDownload, collectPageErrors, type Downloaded } from '../support/file-io';
import { closeToolbarMenu, toolbarButton } from '../support/toolbar';

// Rich speaker notes (plan K8) and the display of imported comment threads. The format bar of the notes pane shows
// while the notes have focus; Open and Download may sit in the "More tools" menu, so they go through `toolbarButton`.

const OPEN = 'Open file (.pptx)';
const DOWNLOAD = 'Download as Microsoft PowerPoint (.pptx)';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const COMMENTS_FIXTURE = path.join(__dirname, '../../fixtures/pptx/comments-modern.pptx');

const notesBox = (page: Page) =>
  page.getByRole('textbox', { name: 'Add notes for the presenter…' });

async function openFile(
  page: Page,
  file: string | { name: string; mimeType: string; buffer: Buffer }
) {
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    toolbarButton(page, OPEN).click(),
  ]);
  await chooser.setFiles(file);
}

const downloadPptx = (page: Page): Promise<Downloaded> =>
  captureDownload(page, async () => {
    await toolbarButton(page, DOWNLOAD).click();
  });

test.describe('slides: rich speaker notes', () => {
  let s: SlidesPage;
  let pageErrors: string[];
  test.beforeEach(async ({ page }) => {
    await page.route(/fonts\.b32n\.io/, (r) => r.abort());
    pageErrors = collectPageErrors(page);
    s = new SlidesPage(page);
    await s.goto('?importConfirmation=never');
  });
  test.afterEach(() => {
    expect(pageErrors, 'uncaught page errors').toEqual([]);
  });

  test('SL-NOT-01 the format bar shows while the notes have focus and bold, italic and underline apply to the selection', async ({
    page,
  }) => {
    const notes = notesBox(page);
    await expect(page.getByRole('toolbar', { name: 'Notes formatting' })).toBeHidden();
    await notes.click();
    await expect(page.getByRole('toolbar', { name: 'Notes formatting' })).toBeVisible();
    await page.keyboard.type('Say hello');
    await page.keyboard.press('Control+a');
    await page.getByRole('button', { name: 'Bold notes text' }).click();
    await page.getByRole('button', { name: 'Italic notes text' }).click();
    await page.getByRole('button', { name: 'Underline notes text' }).click();
    await expect(notes.locator('strong', { hasText: 'Say hello' })).toBeVisible();
    await expect(notes.locator('em')).toHaveCount(1);
    await expect(notes.locator('span[style*="underline"]')).toHaveCount(1);
    await expect(notes).toContainText('Say hello');
  });

  test('SL-NOT-02 bulleted and numbered paragraphs, and Enter continues the list', async ({
    page,
  }) => {
    const notes = notesBox(page);
    await notes.click();
    await page.getByRole('button', { name: 'Bulleted notes list' }).click();
    await page.keyboard.type('first');
    await page.keyboard.press('Enter');
    await page.keyboard.type('second');
    await expect(notes.locator('p[data-list="bullet"]')).toHaveCount(2);
    await page.keyboard.press('Control+a');
    await page.getByRole('button', { name: 'Numbered notes list' }).click();
    await expect(notes.locator('p[data-list="number"]')).toHaveCount(2);
    await page.getByRole('button', { name: 'Numbered notes list' }).click();
    await expect(notes.locator('p[data-list="none"]')).toHaveCount(2);
  });

  test('SL-NOT-03 formatted notes belong to their slide and survive switching slides', async ({
    page,
  }) => {
    const notes = notesBox(page);
    await s.gotoSlide(2);
    await notes.click();
    await page.keyboard.press('Control+b');
    await page.keyboard.type('Bold on slide two');
    await s.gotoSlide(1);
    await expect(notes).not.toContainText('Bold on slide two');
    await s.gotoSlide(2);
    await expect(notes.locator('strong', { hasText: 'Bold on slide two' })).toBeVisible();
  });

  test('SL-NOT-04 formatted notes persist through Download then Open', async ({ page }) => {
    const notes = notesBox(page);
    await notes.click();
    await page.getByRole('button', { name: 'Bulleted notes list' }).click();
    await page.keyboard.press('Control+b');
    await page.keyboard.type('Keep me');
    await page.mouse.click(2, 2); // leave the notes so they commit
    await closeToolbarMenu(page);
    const file = await downloadPptx(page);

    await s.goto('?importConfirmation=never');
    await openFile(page, asUpload(file, PPTX_MIME));
    await expect(
      notes.locator('p[data-list="bullet"] strong', { hasText: 'Keep me' })
    ).toBeVisible();
  });

  test('SL-NOT-05 the presenter panel draws the notes formatting', async ({ page }) => {
    const notes = notesBox(page);
    await notes.click();
    await page.keyboard.press('Control+b');
    await page.keyboard.type('Loud');
    await page.mouse.click(2, 2);
    await s.toolbar('Present').click();
    await page.keyboard.press('s');
    await expect(page.getByText(/Speaker notes · slide 1/)).toBeVisible();
    await expect(page.locator('span', { hasText: /^Loud$/ }).last()).toHaveCSS(
      'font-weight',
      '700'
    );
  });

  test('SL-NOT-06 merely visiting slides with notes records no undo step and no change', async ({
    page,
  }) => {
    const notes = notesBox(page);
    await s.gotoSlide(1);
    await page.evaluate(() => {
      const deck = (window as any).__spindle.deck;
      const [first] = deck.getSlideIds();
      deck.setSlideNotes(first, {
        type: 'doc',
        content: [
          { type: 'paragraph', content: [{ type: 'text', text: 'hello' }] },
          { type: 'paragraph', content: [{ type: 'text', text: 'world' }] },
        ],
      });
      const w = window as any;
      w.__noteSaves = 0;
      const set = deck.setSlideNotes.bind(deck);
      deck.setSlideNotes = (...a: unknown[]) => ((w.__noteSaves += 1), set(...a));
    });
    await expect(notes).toContainText('hello');
    await notes.click();
    await s.gotoSlide(2);
    await s.gotoSlide(1);
    await s.gotoSlide(2);
    await s.gotoSlide(1);
    await expect(notes).toContainText('world');
    expect(await page.evaluate(() => (window as any).__noteSaves)).toBe(0);
  });
});

test.describe('slides: imported comments', () => {
  test('SL-CMT-03 an imported slide comment and its reply show in the panel, not as "no longer attached"', async ({
    page,
  }) => {
    await page.route(/fonts\.b32n\.io/, (r) => r.abort());
    const s = new SlidesPage(page);
    await s.goto('?importConfirmation=never');
    await openFile(page, COMMENTS_FIXTURE);
    await s.toolbar('Comments').click();
    const panel = page.locator('aside', { hasText: 'Comments' });
    await expect(panel.getByText('Is this the final title?')).toBeVisible();
    await expect(panel.getByText('Reviewer One')).toBeVisible();
    await expect(panel.getByText('Reviewer Two')).toBeVisible();
    await expect(panel.getByText('Slide 1', { exact: true })).toBeVisible();
    await expect(panel.getByText('No longer attached')).toHaveCount(0);
    const text = (await panel.innerText()).replace(/\s+/g, ' ');
    expect(text.indexOf('Is this the final title?')).toBeLessThan(text.indexOf('Yes, it is.'));
    await expect(panel.locator('time').first()).toBeVisible();
  });
});
