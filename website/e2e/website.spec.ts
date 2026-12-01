import { expect, test, type Page } from '@playwright/test';

// Runs against the production build (`vite preview`). Guards against the bundle
// shipping two copies of React, which made every embedded editor crash with
// "Cannot read properties of null (reading 'useState')" while still serving the
// page shell. Each test asserts concrete editor UI, so neither the error
// fallback nor a blank page can pass.

const FALLBACK = 'Editor loads in the app';

/** Collect uncaught page errors and console errors for the whole test. */
function watchErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(`pageerror: ${e.message}`));
  page.on('console', (m) => {
    if (m.type() === 'error') errors.push(`console.error: ${m.text()}`);
  });
  return errors;
}

async function expectSheetEditor(page: Page): Promise<void> {
  await expect(page.getByTestId('sheet-canvas')).toBeVisible();
  await expect(page.getByTestId('name-box')).toBeVisible();
  // The grid paints to a real, non-empty canvas.
  await expect
    .poll(() =>
      page.getByTestId('sheet-canvas').evaluate((c: HTMLCanvasElement) => c.width * c.height)
    )
    .toBeGreaterThan(0);
  await expect(page.getByText(FALLBACK)).toHaveCount(0);
}

test.describe('website editors (production build)', () => {
  let errors: string[];
  test.beforeEach(({ page }) => {
    errors = watchErrors(page);
  });
  test.afterEach(() => {
    expect(errors, 'no page or console errors').toEqual([]);
  });

  test('/ mounts the embedded sheet editor', async ({ page }) => {
    await page.goto('/');
    await expectSheetEditor(page);
  });

  test('/demo/sheets mounts the sheet editor', async ({ page }) => {
    await page.goto('/demo/sheets');
    await expectSheetEditor(page);
  });

  test('/demo/docs mounts the docs editor', async ({ page }) => {
    await page.goto('/demo/docs');
    await expect(page.locator('.ProseMirror[contenteditable="true"]')).toBeVisible();
    await expect(page.getByTestId('mode-switch')).toBeVisible();
    await expect(page.getByText(FALLBACK)).toHaveCount(0);
  });

  test('/demo/slides mounts the slides editor', async ({ page }) => {
    await page.goto('/demo/slides');
    await expect(page.locator('[data-slide-stage] [data-slide-id]').first()).toBeVisible();
    await expect(page.locator('[data-slide-thumb]')).not.toHaveCount(0);
    await expect(page.getByText(FALLBACK)).toHaveCount(0);
  });

  test('/demo redirects to /demo/sheets and shows the sheet editor', async ({ page }) => {
    await page.goto('/demo');
    await expect(page).toHaveURL(/\/demo\/sheets$/);
    await expectSheetEditor(page);
  });
});
