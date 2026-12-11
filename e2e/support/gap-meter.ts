import type { Page } from '@playwright/test';
import { installGapMeter, type GapReading } from '../../packages/io/src/xlsx/e2e-support/gap-meter';

// The meter of main-thread responsiveness (the function and its tests are in `packages/io/src/xlsx/e2e-support/gap-meter.ts`, where jest runs and measures it): installed before the page's scripts,
// it starts when a file is chosen in the page and reads the longest time the page went without a turn of its event loop. The Long Tasks API is not used (WebKit does not have it).
export type { GapReading };

/** Installs the meter in every page the context makes from now on; call before `goto`. */
export async function installGapMeterOn(page: Page): Promise<void> {
  await page.addInitScript(installGapMeter);
}

/** Starts the meter by hand (a run that is not started by choosing a file). */
export async function startGapMeter(page: Page): Promise<void> {
  await page.evaluate(() =>
    (window as unknown as { __gapMeter: { start(): void } }).__gapMeter.start()
  );
}

/** Stops the meter after two frames have been painted (the last task of an open is the paint of its result) and reads it. */
export async function stopGapMeter(page: Page): Promise<GapReading> {
  await page.evaluate(
    () =>
      new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve()))
      )
  );
  return page.evaluate(() =>
    (window as unknown as { __gapMeter: { stop(): GapReading } }).__gapMeter.stop()
  );
}
