import { defineConfig, devices } from '@playwright/test';

// Smoke check for the marketing site (website/) against its production build.
// Separate from playwright.config.ts so the editor e2e suite and its webServers
// are unaffected. Build first: `npm run build` in website/ (CI does this).
const CI = !!process.env.CI;

export const WEBSITE_PORT = 4871;

export default defineConfig({
  testDir: './website/e2e',
  outputDir: './website/e2e/.results',
  forbidOnly: CI,
  retries: CI ? 2 : 0,
  failOnFlakyTests: CI,
  reporter: CI ? [['github'], ['list']] : [['list']],
  timeout: 30_000,
  expect: { timeout: 10_000 },
  use: {
    baseURL: `http://127.0.0.1:${WEBSITE_PORT}`,
    trace: 'retain-on-failure',
    viewport: { width: 1280, height: 800 },
  },
  projects: [{ name: 'chromium', use: { ...devices['Desktop Chrome'] } }],
  webServer: {
    command: `npm run preview -- --port ${WEBSITE_PORT} --strictPort --host 127.0.0.1`,
    cwd: 'website',
    url: `http://127.0.0.1:${WEBSITE_PORT}`,
    reuseExistingServer: !CI,
  },
});
