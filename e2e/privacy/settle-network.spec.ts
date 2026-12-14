import { test, expect, type Page } from '@playwright/test';
import { settleNetwork, trackExternalRequests } from '../support/fonts';

// Self-test of the helper the privacy specs end on (e2e/support/fonts.ts settleNetwork). It uses a
// page served by a route (no app, no real network), so it runs on every browser in a few seconds.
const ORIGIN = 'http://127.0.0.1:4599';

async function serve(page: Page, script: string, slow: Record<string, number> = {}): Promise<void> {
  await page.route(`${ORIGIN}/**`, async (route) => {
    const path = new URL(route.request().url()).pathname;
    if (path === '/') {
      return route.fulfill({
        contentType: 'text/html',
        body: `<!doctype html><title>t</title><script>${script}</script>`,
      });
    }
    if (path === '/never') return; // never answered: stays in flight
    await new Promise((r) => setTimeout(r, slow[path] ?? 0));
    return route.fulfill({ contentType: 'text/plain', body: 'ok' });
  });
}

test.describe('settleNetwork', () => {
  test('waits for a slow local request to finish', async ({ page }) => {
    const external = await trackExternalRequests(page);
    await serve(page, `fetch('/slow')`, { '/slow': 1200 });
    let finished = false;
    page.on('requestfinished', (r) => {
      if (r.url().endsWith('/slow')) finished = true;
    });
    await page.goto(`${ORIGIN}/`);
    await settleNetwork(page);
    expect(finished).toBe(true);
    expect(external).toEqual([]);
  });

  test('records an external request that starts late, inside the quiet window', async ({
    page,
  }) => {
    const external = await trackExternalRequests(page);
    await serve(
      page,
      `setTimeout(() => fetch('https://late.example/beacon').catch(() => {}), 300)`
    );
    await page.goto(`${ORIGIN}/`);
    await settleNetwork(page);
    expect(external).toEqual(['https://late.example/beacon']);
  });

  test('a request started by a response restarts the window', async ({ page }) => {
    const external = await trackExternalRequests(page);
    await serve(
      page,
      `fetch('/a').then(() => new Promise((r) => setTimeout(r, 350))).then(() => fetch('https://chained.example/x')).catch(() => {})`,
      { '/a': 400 }
    );
    await page.goto(`${ORIGIN}/`);
    await settleNetwork(page);
    expect(external).toEqual(['https://chained.example/x']);
  });

  test('a request that never ends fails the wait and names it', async ({ page }) => {
    await trackExternalRequests(page);
    await serve(page, `fetch('/never').catch(() => {})`);
    await page.goto(`${ORIGIN}/`);
    await expect(settleNetwork(page, { maxMs: 800 })).rejects.toThrow(
      /not quiet after 800 ms; 1 request\(s\) in flight: http:\/\/127\.0\.0\.1:4599\/never/
    );
  });

  test('needs trackExternalRequests first', async ({ page }) => {
    await expect(settleNetwork(page)).rejects.toThrow(/call trackExternalRequests/);
  });
});
