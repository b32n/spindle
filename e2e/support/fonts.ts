import type { Page, Request } from '@playwright/test';

interface Activity {
  /** Requests that started and have neither finished nor failed (every origin, as Playwright reports them). */
  pending: Set<Request>;
  /** When a request last started or ended. */
  last: number;
}
const activities = new WeakMap<Page, Activity>();

const isLocal = (url: string) =>
  /^(https?:\/\/(127\.0\.0\.1|localhost)[:/]|data:|blob:|about:)/.test(url);

/**
 * Serves stylesheet requests to `cssHosts` with an empty stylesheet (200) or, with `fail`, aborts them,
 * aborts every other external request, and returns the list of external URLs the page asked for.
 * Register before `goto`.
 */
export async function trackExternalRequests(
  page: Page,
  opts: { cssHosts?: string[]; fail?: boolean } = {}
): Promise<string[]> {
  const seen: string[] = [];
  const activity: Activity = { pending: new Set(), last: Date.now() };
  activities.set(page, activity);
  page.on('request', (req) => {
    activity.pending.add(req);
    activity.last = Date.now();
    if (!isLocal(req.url())) seen.push(req.url());
  });
  const ended = (req: Request) => {
    activity.pending.delete(req);
    activity.last = Date.now();
  };
  page.on('requestfinished', ended);
  page.on('requestfailed', ended);
  await page.route(
    (url) => !isLocal(url.href),
    (route) => {
      const host = new URL(route.request().url()).host;
      if (!opts.fail && opts.cssHosts?.includes(host)) {
        return route.fulfill({
          status: 200,
          contentType: 'text/css',
          body: '/* test stylesheet */',
        });
      }
      return route.abort();
    }
  );
  return seen;
}

export const FONT_LINKS = 'link[data-spindle-fonts]';

/**
 * Waits until the page has been quiet for `quietMs`: two animation frames have passed and every request
 * that started (any origin) has finished or failed, with no new one starting for `quietMs`. Needs
 * `trackExternalRequests(page)` registered before `goto`.
 *
 * This replaces `waitForLoadState('networkidle')`, which asks a similar question (no request for 500 ms)
 * through Playwright's frame-level idle timer. On Firefox under CPU load that timer did not fire within
 * 30 s in a share of runs for the docs demo, although Playwright's own request events showed nothing in
 * flight and the page was loaded; the reason is not confirmed (diagnosis: docs/testing/README.md,
 * "Privacy guard"). Here the count comes from
 * the same `request` events that fill the list `trackExternalRequests` returns, so for "did the page
 * ask an external host" it is at least as strong: an external request is recorded the moment it
 * starts, and any request that starts before the quiet window ends (also one started by an earlier
 * response) restarts the window. It is a superset of networkidle: it also counts worker requests and
 * EventSource, which networkidle ignores, so a request that never finishes fails the wait after
 * `maxMs` (listing the URLs) instead of being ignored. The quiet window starts at the last request
 * start or finish.
 */
export async function settleNetwork(
  page: Page,
  opts: { quietMs?: number; maxMs?: number } = {}
): Promise<void> {
  const activity = activities.get(page);
  if (!activity) throw new Error('settleNetwork: call trackExternalRequests(page) before goto');
  const { quietMs = 500, maxMs = 20_000 } = opts;
  const deadline = Date.now() + maxMs;
  await page.waitForLoadState('load');
  await page.evaluate(
    () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)))
  );
  for (;;) {
    if (activity.pending.size === 0 && Date.now() - activity.last >= quietMs) {
      // A round trip to the page delivers every event the browser emitted before it, so a request
      // that started just before the window ended is seen (and restarts the window) before we return.
      await page.evaluate(() => 0);
      if (activity.pending.size === 0 && Date.now() - activity.last >= quietMs) return;
    }
    if (Date.now() > deadline) {
      const urls = [...activity.pending].map((r) => r.url());
      throw new Error(
        `settleNetwork: not quiet after ${maxMs} ms; ${urls.length} request(s) in flight: ${urls.join(', ')}`
      );
    }
    await new Promise((r) => setTimeout(r, 50));
  }
}
