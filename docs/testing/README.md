# Testing guide

Spindle has two layers of automated tests. Use the cheapest one that can catch the bug.

| Layer | Runner | Lives in | Use it for |
|---|---|---|---|
| Unit | Jest (per package) | `packages/*/src/**/*.test.ts` | The formula engine, selection/commands logic, collab bindings, and **file round-trips (CSV / XLSX / DOCX import & export)**. Fast, no browser. |
| E2E | Playwright | `e2e/` | Anything that needs a real browser: pointer gestures, focus, keyboard shortcuts, canvas/DOM interaction, clipboard, dialogs, present mode, and two-client collaboration. |

> **Rule:** the formula engine and file round-trips stay in fast unit tests. Do not
> re-test them through the browser; E2E only proves the UI is wired to them.

> **Rule:** every bug fix ships with a regression test. If the bug is observable in the
> browser (almost every UI bug), that is an E2E test that fails before the fix and passes after.
> Commit the failing test first, then the fix, so the history shows the reproduction.

The full list of scenarios (with stable IDs and status) is in [`scenarios.md`](./scenarios.md).

## Running unit tests

```bash
npm ci
npm run build          # cross-package types resolve through each package's dist/
npm test               # all workspaces
npm test -w @b32nio/spindle-sheets-core -- formula   # one package, name filter
```

## DOCX fidelity corpus

`fixtures/docx/` holds a corpus of authored `.docx` files and golden snapshots of what the importer
does with them (imported model, loss report, import -> export -> import diff), losses included.
It is a unit-level measurement, not a browser test: Jest runs it as part of `npm test`
(`packages/docs-core/src/fidelity/`), and CI also runs the CLI against the built packages.

```bash
npm run docs:docx-fidelity          # compare with the goldens (needs `npm run build`)
npm run docs:docx-fidelity:update   # deliberately regenerate goldens, then review `git diff`
```

CI fails only when a snapshot *changes* unexpectedly, never because a loss exists, so an importer
improvement lands as a reviewed golden update. The packages job also writes a readable per-file report
(import errors and warnings, itemised losses, snapshot status, round-trip differences) to the job
summary and uploads it as the `docx-fidelity-report-node<version>` artifact; locally,
`npm run docs:docx-fidelity -- --report md` prints the same thing. See [`fixtures/docx/README.md`](../../fixtures/docx/README.md)
for how to add a fixture and the coverage matrix.

## Running E2E tests

Playwright starts the demo apps itself (`playwright.config.ts` → `webServer`):
sheets `:5175`, docs `:5176`, slides `:5177` (Vite, aliased to package `src/`, so no build is needed)
and the reference collab relay on `ws://127.0.0.1:1234`.

```bash
npx playwright install --with-deps chromium firefox webkit   # once
npm run test:e2e                      # everything, all browsers
npm run test:e2e:smoke                # only @smoke scenarios
npx playwright test --project=chromium e2e/sheets/selection.spec.ts
npx playwright test -g "S-SEL-07"     # by scenario ID
npm run test:e2e:ui                   # Playwright UI mode (time-travel, locator picker)
npx playwright test --repeat-each=3 --project=chromium   # stability check before merging
npm run test:visual                   # visual regression (baselines come from CI, see below)
npm run a11y:baseline                 # regenerate the axe baseline (deliberately)
```

Servers are reused locally if already running (`npm run dev` in an example), and always started fresh in CI.

### Debugging

- **UI mode** (`npm run test:e2e:ui`): watch a test step by step, pick locators, re-run on save.
- **Headed + inspector:** `npx playwright test <file> --headed --debug`.
- **Traces:** failures keep a trace under `e2e/.results/<test>/trace.zip`; open with
  `npx playwright show-trace <zip>`. In CI download the `e2e-failure-artifacts-N` artifact
  (traces, screenshots, videos) or the merged `playwright-html-report`.
- **HTML report:** `npx playwright show-report e2e/.report`.

## How the editors are driven

- **Sheets** is a `<canvas>`; cells have no DOM. The page object (`e2e/support/sheets.ts`) converts
  `(row, col)` to pixels (header 100×20, cells 100×20). State is read from
  `data-selection` / `data-active-cell` on the canvas (`data-testid="sheet-canvas"`), the name box
  (`data-testid="name-box"`) and the model handle `window.__spindle.workbook`.
- **Docs** edits a hidden ProseMirror instance (`.ProseMirror`, off-screen) and paints pages as DOM
  (`.page`, `.page-content`). Click rendered text, then type; assert on the hidden editor's DOM.
- **Slides** renders elements as DOM (`[data-element-id]`, `[data-slide-stage]`, `[data-handle]`);
  the model handle is `window.__spindle.deck`.

The demos expose `window.__spindle` purely as a test hook (no network, no telemetry).

## Writing stable tests (no sleeps)

- Use role / test-id locators and **web-first assertions** (`await expect(locator).toHaveText(...)`,
  `expect.poll(...)`). Never use `page.waitForTimeout`.
- Wait on an observable state, not time. Examples already in the support files:
  `gotoSlide()` waits for the stage to show the slide; docs `clickText()`/`typeText()`/`press()`
  wait for the ProseMirror selection to be mirrored before the next key (ProseMirror applies
  selection asynchronously, so keys sent immediately act on a stale caret).
- Collaboration tests use one room per test (`room = ...${testInfo.testId}`), a fresh
  browser context per peer, wait for the "· connected" banner, and use a *witness* peer before
  adding a late joiner. Compare text with the remote-cursor widgets stripped (docs `headingText`).
- Chromium-only features (real clipboard read/write) use `test.skip(browserName !== 'chromium', reason)`.

## Resilience, large data and touch

- **Collaboration outages** (`e2e/*/resilience.spec.ts`): `e2e/support/relay.ts` has `NetworkProxy`
  (a TCP proxy in front of the shared relay: `stop()`/`start()` simulate an outage, `drop()` cuts
  open connections; the relay keeps its room) and `RelayProcess` (the real `examples/collab-server`
  as a child process you can `kill()` and `start()` again, which loses the room like a crash).
  Point the demo at them with `?ws=<proxy.url>`. Wait for the status text (`· offline` /
  `· connected`) instead of sleeping.
- **Large data** (`*/large-data.spec.ts`): inputs are generated at test time (`e2e/support/generated.ts`).
  Budgets are deliberately generous (at least ~5x the measured time) and assert *usability*, not speed;
  the measured numbers are logged (`[S-BIG-01] load ... ms`). Tighten them only with data.
- **Touch** (`e2e/mobile/*.spec.ts`, tagged `@mobile`): run by the `mobile-chrome` (Pixel 7) and
  `mobile-safari` (iPhone 14) projects only; the desktop projects ignore that folder. Use
  `page.touchscreen.tap`; raw drags need CDP `Input.dispatchTouchEvent` (Chromium only).

## Accessibility (axe) ratchet

`e2e/a11y/a11y.spec.ts` scans each demo with `@axe-core/playwright` in key states (initial load, a dialog,
the comments panel, slides present mode). Known violations are recorded in `e2e/a11y/baseline.json` as
`"<app>/<state>/<axe rule id>": <offending node count>`. The test **fails** on a violation that is new or has
more nodes than the baseline, and **also fails when a baseline entry no longer occurs (or occurs less)**, so the
baseline can only shrink. After fixing violations run `npm run a11y:baseline` and commit the smaller file; never
use it to hide a new violation.

## Visual regression

`e2e/visual/visual.spec.ts` (Chromium only, project `visual`) takes `toHaveScreenshot` shots of each app's
toolbar, a formatted sheet region, a paginated docs page and a slide with shapes. It is opt-in
(`PW_VISUAL=1`, set by the `Visual (chromium)` CI job and the nightly); the other projects ignore `e2e/visual`.
Text is made deterministic by embedding a Liberation Sans subset under every font family the demos request
(`e2e/support/visual.ts`, fonts in `e2e/fixtures/fonts`), animations and carets are disabled and remote cursors hidden.

**Baselines come from the pinned Playwright container job, not locally** (`e2e/visual/__screenshots__`; local machines
differ in anti-aliasing and the emoji font). `e2e.yml` runs every Playwright job in
`mcr.microsoft.com/playwright:v1.64.1-noble` (keep the tag equal to `@playwright/test`; this also avoids the slow
`playwright install-deps` apt step), so runner-image updates cannot shift fonts. The embedded test font is registered as
`SpindleVisualSans` (forced onto the DOM) plus aliases for canvas text, and `fontsReady` fails if any face is not loaded.
To add or update a baseline:

1. Push the change; the `Visual (chromium)` job fails and uploads `visual-failure-artifacts`.
2. `gh run download <run-id> -n visual-failure-artifacts -D /tmp/visual-artifacts` and copy each
   `*-actual.png` (under `e2e/.results`, for a changed shot) over `e2e/visual/__screenshots__/<name>.png`; a brand new shot arrives already named correctly in `e2e/visual/__screenshots__`.
3. Review the images, commit, push; the job is green. `npm run test:visual` runs it locally (expect diffs there).

## Keyboard-only flows

`e2e/*/keyboard.spec.ts` (`S-KBD-*`, `D-KBD-*`, `SL-KBD-*`) complete real tasks without the mouse and assert focus
is never lost and has a visible indicator. Programmatic `locator.focus()` stands in for tabbing only where Tab
cannot get there yet (each such place is a `test.fixme` with an issue).

## Adding a scenario

1. Pick the area file in `e2e/<editor>/` (or add one) and an unused ID: `S-` sheets, `D-` docs, `SL-` slides,
   then an area code and number, e.g. `S-FRZ-03`.
2. Write `test('S-FRZ-03 freeze survives undo', async ...)`. Add `@smoke` to the title only for
   the handful of fast, high-value happy paths.
3. If the product is broken, write the test anyway, mark it `test.fixme('ID title', ...)`, and put a
   `// Bug: ...` comment directly above it describing the bug plus the issue URL. File the issue first.
4. Regenerate the map: `npm run docs:scenarios` (CI-friendly check: `npm run docs:scenarios:check`).
   Add intentional gaps to `GAPS` in `scripts/testing/scenarios.mjs`.
5. Run it repeatedly: `npx playwright test -g "S-FRZ-03" --repeat-each=10 --workers=4`.

## Fixing a bug (regression-test workflow)

1. Reproduce in a new E2E test (or unit test for pure logic). Commit it failing.
2. Fix the root cause. Commit.
3. The test (and, where sensible, a unit test) must pass; remove any `fixme`.

## CI

`.github/workflows/e2e.yml` runs on every pull request and push to `master`: Node 22, `npm ci`, build,
cached Playwright browsers, 4 shards, blob reports merged into an HTML report, and
traces/screenshots/videos uploaded on failure. It also builds the three demos for production and runs the
`@smoke` subset on Chromium against `vite preview` (`npm run build:demos` then `npm run test:e2e:preview`
locally). The aggregate job **`e2e-result`** is the single check to require (see below); it fails if any
shard or the production smoke failed, or if `docs/testing/scenarios.md` is stale.

**Flaky tests fail the run.** CI keeps `retries: 2` so a failure still produces traces, but
`failOnFlakyTests` makes a test that only passed on a retry fail its shard; the flaky tests are listed in the
job summary of the *Merge reports* job. Fix the test (or product race), do not retry around it.

`.github/workflows/e2e-nightly.yml` (nightly + manual `workflow_dispatch`) runs everything on all three
browsers with `--retries=0 --repeat-each=5` in 12 shards and lists every test that failed in any repeat.
Reproduce locally with `npx playwright test -g "ID" --repeat-each=10 --workers=4`.

### Making `e2e-result` required

Repository → **Settings → Branches → Branch protection rules** (or **Rules → Rulesets**) for `master`:
enable *Require status checks to pass before merging*, search for **`e2e-result`** (and the existing
`Packages (build · type-check · test · lint)` / `Website (type-check · build)` checks), select them, save.
The check name only appears in the search box after the workflow has run once on the repository.

## Local git hooks

`npm install` runs the `prepare` script, which installs `simple-git-hooks`
(skipped in CI, outside a git checkout, or with `SKIP_GIT_HOOKS=1`; it never fails an install).

- **pre-commit** (`lint-staged`): ESLint `--fix` on staged `packages/*/src`, then per affected package
  `tsc --noEmit` and `jest --findRelatedTests`; Prettier + e2e type-check for staged `e2e/` files.
- **pre-push**: nothing by default. `SPINDLE_PREPUSH_E2E=1 git push` runs the `@smoke` E2E subset first.
- Bypass once with `git commit --no-verify` (CI still runs everything).

## Privacy guard (no third-party network)

Spindle must not talk to a third party on its own. Two checks enforce it:

- `npm run check:network` (CI "Packages" job, also runnable locally): scans `packages/*/src` (non-test files) for
  `fetch`/`XMLHttpRequest`/`sendBeacon`/`EventSource`/`new WebSocket` and hard-coded `http(s)://` hosts that are not on the
  allow-list in `scripts/check-no-network.mjs`. A documented, opt-in exception carries a `// network-allow: <reason>` comment.
- `e2e/privacy/no-third-party.spec.ts` (P-NET-*): loads each demo with default settings, exercises fonts and insert dialogs, and fails on any
  request that leaves localhost except the default font mirror (`fonts.b32n.io`); with `fontSource: local` any external request fails.
  The specs end on `settleNetwork` (`e2e/support/fonts.ts`, self-tested by `e2e/privacy/settle-network.spec.ts`): every request
  that started has finished and none started for 500 ms. It replaces `waitForLoadState('networkidle')`
  (Playwright's frame-level idle timer). Diagnosis: on Firefox under CPU load (8 busy loops, 4 workers) that timer did not fire within
  30 s in a share of runs (P-NET-05 failed 11/20, P-NET-04 1/20), while Playwright's own `request` / `requestfinished` events showed
  nothing in flight and the page was loaded (`readyState` complete). The reason is not confirmed. The helper counts the same request
  events that fill the `external` list, so the privacy assertions are unchanged.
