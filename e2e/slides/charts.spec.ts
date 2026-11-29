import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { test, expect, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { SlidesPage } from '../support/slides';
import {
  asUpload,
  captureDownload,
  collectAlerts,
  collectPageErrors,
  fixture,
} from '../support/file-io';
import { closeToolbarMenu, toolbarButton } from '../support/toolbar';

// Charts from an imported PPTX drawn read-only (plan X11b). Bar, column, line and single-series pie charts with a usable cached
// chart part show as an SVG in the stage, the filmstrip and present mode; scatter (and the other charts the reader does not
// draw) keep the labelled placeholder. The chart parts are never rewritten: Download then Open keeps them byte for byte.

const OPEN = 'Open file (.pptx)';
const DOWNLOAD = 'Download as Microsoft PowerPoint (.pptx)';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const CHARTS = path.resolve(__dirname, '../../fixtures/pptx/charts.pptx');
const CHART_PART = /^ppt\/charts\/chart\d+\.xml$/;

const openFile = async (
  page: Page,
  file: string | { name: string; mimeType: string; buffer: Buffer }
) => {
  const [chooser] = await Promise.all([
    page.waitForEvent('filechooser'),
    toolbarButton(page, OPEN).click(),
  ]);
  await chooser.setFiles(file);
};

interface Drawn {
  label: string;
  rects: number;
  circles: number;
  paths: number;
}

/** What each drawn chart (an `svg` inside an opaque chart element) of the slide on the stage holds. */
const drawnCharts = (page: Page): Promise<Drawn[]> =>
  page.evaluate(() =>
    [...document.querySelectorAll('[data-slide-stage] [data-opaque-chart] svg')].map((svg) => ({
      label: svg.getAttribute('aria-label') ?? '',
      // bars: the rects that are neither the background nor a 10 x 10 legend swatch
      rects: [...svg.querySelectorAll('rect')].filter(
        (r) => r.getAttribute('fill') !== '#ffffff' && r.getAttribute('width') !== '10'
      ).length,
      circles: svg.querySelectorAll('circle').length,
      paths: svg.querySelectorAll('path').length,
    }))
  );

/** Open a deck and wait until the import has replaced the deck (the demo records it in `__lastOpened`). */
const openDeck = async (
  page: Page,
  s: SlidesPage,
  file: Parameters<typeof openFile>[1],
  name: string,
  slides: number
) => {
  await openFile(page, file);
  await expect
    .poll(() =>
      page.evaluate(
        () => (window as unknown as { __lastOpened?: { fileName: string } }).__lastOpened?.fileName
      )
    )
    .toBe(name);
  await expect(s.thumbs).toHaveCount(slides);
};

const chartParts = async (bytes: Buffer): Promise<string[]> => {
  const zip = await JSZip.loadAsync(bytes);
  const hashes: string[] = [];
  for (const name of Object.keys(zip.files).filter((f) => CHART_PART.test(f)))
    hashes.push(
      createHash('sha256')
        .update(await zip.file(name)!.async('uint8array'))
        .digest('hex')
    );
  return hashes.sort();
};

test.describe('slides: charts drawn read-only', () => {
  let s: SlidesPage;
  let pageErrors: string[];
  let alerts: string[];
  test.beforeEach(async ({ page }) => {
    await page.route(/fonts\.b32n\.io/, (r) => r.abort());
    pageErrors = collectPageErrors(page);
    alerts = collectAlerts(page);
    s = new SlidesPage(page);
  });
  test.afterEach(() => {
    expect(pageErrors, 'uncaught page errors').toEqual([]);
    expect(alerts, 'unexpected alert dialogs').toEqual([]);
  });

  test('SL-CHT-01 @smoke the charts deck draws its bar, line and pie charts as svg with their series and points, and keeps the scatter placeholder', async ({
    page,
  }) => {
    await s.goto('?importConfirmation=never');
    await openDeck(page, s, CHARTS, 'charts.pptx', 4);
    const count = 4;

    const drawn: Drawn[] = [];
    let placeholders = 0;
    for (let n = 1; n <= count; n++) {
      await s.gotoSlide(n);
      await expect(s.slide).toBeVisible();
      drawn.push(...(await drawnCharts(page)));
      placeholders += await s.stage
        .locator('[data-opaque-kind="chart"]:not([data-opaque-chart])')
        .count();
      for (const holder of await s.stage
        .locator('[data-opaque-kind="chart"]:not([data-opaque-chart])')
        .all())
        await expect(holder).toContainText('(kept, not editable)');
    }
    expect(drawn).toHaveLength(3);
    expect(placeholders).toBe(1);

    const bar = drawn.find((d) => /\b(bar|column) chart, 2 series/.test(d.label))!;
    expect(bar.label).toMatch(/4 categories$/);
    expect(bar.rects).toBe(8); // 2 series x 4 categories
    const line = drawn.find((d) => /\bline chart, 2 series/.test(d.label))!;
    expect(line.label).toMatch(/4 categories$/);
    expect(line.circles).toBe(8);
    const pie = drawn.find((d) => /\bpie chart, 1 series/.test(d.label))!;
    expect(pie.label).toMatch(/4 categories$/);
    expect(pie.paths).toBe(4);
    for (const d of drawn) expect(d.label).not.toMatch(/scatter/);
  });

  test('SL-CHT-02 a chart is drawn in the stage, the filmstrip thumbnails and present mode, and still reads as kept, not editable', async ({
    page,
  }) => {
    await s.goto('?importConfirmation=never');
    await openDeck(page, s, fixture('transitions-charts.pptx'), 'transitions-charts.pptx', 3);
    const chartSlide = await page.evaluate(() => {
      const deck = (window as any).__spindle.deck;
      return (
        deck
          .getSlideIds()
          .findIndex((id: string) =>
            deck.getElementsForSlide(id).some((e: any) => e.type === 'opaque')
          ) + 1
      );
    });
    expect(chartSlide).toBeGreaterThan(0);
    await s.gotoSlide(chartSlide);

    const inStage = s.stage.locator('[data-opaque-chart]');
    await expect(inStage).toHaveCount(1);
    await expect(inStage.locator('svg')).toHaveAccessibleName(
      /(bar|column) chart, 2 series.*4 categories/
    );
    await expect(inStage).toHaveAttribute('data-opaque-note', /\(kept, not editable\)$/);
    await expect(page.locator('[data-slide-thumb] [data-opaque-chart] svg')).toHaveCount(1);

    await toolbarButton(page, 'Present').click();
    await expect(page.getByRole('button', { name: 'Exit (Esc)' })).toBeVisible();
    await expect.poll(() => page.locator('[data-opaque-chart] svg').count()).toBeGreaterThan(2); // stage, thumbnail and present
    await page.keyboard.press('Escape');
  });

  test('SL-CHT-03 a drawn chart selects, moves, resizes, undoes and deletes like any element', async ({
    page,
  }) => {
    await s.goto('?importConfirmation=never');
    await openDeck(page, s, fixture('transitions-charts.pptx'), 'transitions-charts.pptx', 3);
    const found = await page.evaluate(() => {
      const deck = (window as any).__spindle.deck;
      for (const slideId of deck.getSlideIds()) {
        const el = deck.getElementsForSlide(slideId).find((e: any) => e.type === 'opaque');
        if (el) return { slideId, id: el.id as string };
      }
      return undefined;
    });
    expect(found).toBeDefined();
    const n = (await s.slideIds()).indexOf(found!.slideId) + 1;
    await s.gotoSlide(n);
    await s.click(found!.id);
    await s.expectSelection([found!.id]);
    const before = await s.el(found!.id);
    const { scale } = await s.toPage(0, 0);

    // move: drag the body; the chart stays drawn
    const c = await s.elementCenter(found!.id);
    await s.drag({ x: c.x, y: c.y }, { x: c.x + 40 * scale, y: c.y + 20 * scale });
    await expect
      .poll(async () => Math.round((await s.el(found!.id)).x - before.x))
      .toBeGreaterThan(20);
    await expect(s.stage.locator('[data-opaque-chart] svg')).toHaveCount(1);

    // resize: drag the SE handle; the svg is redrawn to the new frame
    const hb = (await page.locator('[data-handle="se"]').boundingBox())!;
    await s.drag(
      { x: hb.x + hb.width / 2, y: hb.y + hb.height / 2 },
      { x: hb.x + hb.width / 2 + 50 * scale, y: hb.y + hb.height / 2 + 30 * scale }
    );
    await expect.poll(async () => (await s.el(found!.id)).w).toBeGreaterThan(before.w + 20);
    await expect(s.stage.locator('[data-opaque-chart] svg')).toHaveCount(1);

    // undo twice restores the frame
    await page.evaluate(() => {
      const d = (window as any).__spindle.deck;
      d.undo();
      d.undo();
    });
    await expect.poll(async () => Math.round((await s.el(found!.id)).w)).toBe(Math.round(before.w));
    expect(Math.round((await s.el(found!.id)).x)).toBe(Math.round(before.x));
    await expect(s.stage.locator('[data-opaque-chart] svg')).toHaveCount(1);

    await s.click(found!.id);
    await page.keyboard.press('Delete');
    await expect(s.stage.locator('[data-opaque-chart]')).toHaveCount(0);
  });

  test('SL-CHT-04 Download then Open keeps every chart part byte for byte and the drawn charts', async ({
    page,
  }) => {
    await s.goto('?importConfirmation=never');
    await openDeck(page, s, CHARTS, 'charts.pptx', 4);
    await closeToolbarMenu(page);

    const file = await captureDownload(page, async () => {
      await toolbarButton(page, DOWNLOAD).click();
    });
    const before = await chartParts(readFileSync(CHARTS));
    expect(before).toHaveLength(4);
    expect(await chartParts(file.bytes)).toEqual(before);

    // a fresh page, so the charts can only come from the downloaded file
    await s.goto('?importConfirmation=never');
    await openDeck(page, s, asUpload(file, PPTX_MIME), file.fileName, 4);
    const count = 4;
    let svgs = 0;
    for (let n = 1; n <= count; n++) {
      await s.gotoSlide(n);
      svgs += (await drawnCharts(page)).length;
    }
    expect(svgs).toBe(3);
  });
});
