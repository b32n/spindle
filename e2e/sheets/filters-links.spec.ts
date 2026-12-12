import { test, expect, type Page } from '@playwright/test';
import path from 'node:path';
import JSZip from 'jszip';
import { SheetsPage } from '../support/sheets';
import {
  asUpload,
  captureDownload,
  collectAlerts,
  collectPageErrors,
  openViaChooser,
} from '../support/file-io';
import { dumpWorkbook } from '../support/sheets-dump';

// Filters, sort state and hyperlinks of a file (S10). A filtered workbook opens with its filter state and the rows it hides (S-FLT-04, S-FLT-05),
// an internal link moves the selection by a click, a button and the keyboard (S-LNK-02 to S-LNK-04, S-LNK-06), and an external link opens through an anchor
// that cannot reach the page (S-LNK-05). Every assertion waits on the model or the DOM state, never on timing.

const OPEN = 'Open file (.xlsx, .csv, .tsv)';
const FIXTURES = path.resolve(__dirname, '..', '..', 'fixtures', 'xlsx');
const FILTERS_XLSX = path.join(FIXTURES, 'filters-sort.xlsx');
const LINKS_XLSX = path.join(FIXTURES, 'links.xlsx');

/** The file opens without the confirmation dialog (what a file loses is the subject of the import-loss specs). */
const OPEN_QUERY = '?importConfirmation=never';

const activeSheetName = (page: Page) =>
  page.evaluate(() => (window as any).__spindle.workbook.getSheet().name as string);

test.describe('sheets: filters and links of a file', () => {
  test.describe.configure({ timeout: 120_000 });
  let sheet: SheetsPage;
  let pageErrors: string[];
  let alerts: string[];
  test.beforeEach(async ({ page }) => {
    pageErrors = collectPageErrors(page);
    alerts = collectAlerts(page);
    sheet = new SheetsPage(page);
    await sheet.goto(OPEN_QUERY);
  });
  test.afterEach(() => {
    expect(pageErrors, 'uncaught page errors').toEqual([]);
    expect(alerts, 'unexpected alert dialogs').toEqual([]);
  });

  test.describe('a filtered workbook', () => {
    test.beforeEach(async ({ page }) => {
      await openViaChooser(page, OPEN, FILTERS_XLSX);
      // the lazy import of the reader can take long on a loaded machine: wait on the model
      await expect
        .poll(async () => (await dumpWorkbook(page, 12, 8)).length, { timeout: 60_000 })
        .toBe(5);
    });

    test('S-FLT-04 opening a filtered workbook gives its filter state and the rows it hides, and clearing the filters shows them again @smoke', async ({
      page,
    }) => {
      const [filters, recomputed, extras, sorted, formatted] = await dumpWorkbook(page, 12, 8);
      // criteria the editor evaluates: the file's hidden rows are the filters' (the data rows 4 to 6 fail), nothing is hidden by hand
      expect(filters.filter).toMatchObject({
        range: 'A1:D6',
        columns: [
          { column: 'A', criteria: { type: 'custom', values: ['East', 'North'] } },
          { column: 'B', criteria: { type: 'greaterThan', value: 4 } },
        ],
        sortOrder: [{ column: 'B', direction: 'desc' }],
        hiddenRows: [4, 5, 6],
      });
      // "begins with A" and "between 3 and 9": rows 3, 5, 7 and 8 fail them; row 9 passes both and was hidden by hand
      expect(recomputed.filter).toMatchObject({
        range: 'A1:C10',
        columns: [
          { column: 'A', criteria: { type: 'startsWith', value: 'A' } },
          { column: 'B', criteria: { type: 'between', min: 3, max: 9 } },
        ],
        hiddenRows: [3, 5, 7, 8, 9],
      });
      const byHand = await page.evaluate(() => {
        const sh = (window as any).__spindle.workbook.getSheet(
          (window as any).__spindle.workbook.getData().sheets[1].id
        );
        return Array.from({ length: 12 }, (_, r) => r)
          .filter((r) => sh.isRowHidden(r))
          .map((r) => r + 1);
      });
      expect(byHand).toEqual([9]);
      // criteria the editor keeps without evaluating (top 10, a date group, a rule, a colour, an icon): the rows the file hid stay hidden by hand
      expect(extras.filter.range).toBe('A1:G9');
      expect(extras.filter.columns.map((c) => c.column)).toEqual(['B', 'C', 'D', 'E', 'F', 'G']);
      expect(
        extras.filter.columns
          .slice(0, 5)
          .every((c) => (c.criteria as { type: string }).type === 'extra')
      ).toBe(true);
      expect(extras.filter.hiddenRows).toEqual([3, 5, 7]);
      // a sort the file records with no filter
      expect(sorted.filter).toMatchObject({
        range: undefined,
        sortOrder: [{ column: 'A', direction: 'desc' }],
        sortRange: 'A2:B4',
        hiddenRows: [],
      });

      // value lists name the text the cells show (1.50 for 1.5 in 0.00, 25%, 01/01/2025, $1,234.50): the filters hide the rows the file hid (3, 5 and 6)
      expect(formatted.filter).toMatchObject({
        range: 'A1:D6',
        columns: [
          { column: 'A', criteria: { type: 'custom', values: ['1.50'] } },
          { column: 'B', criteria: { type: 'custom', values: ['25%'] } },
          { column: 'C', criteria: { type: 'custom', values: ['01/01/2025'] } },
          { column: 'D', criteria: { type: 'custom', values: ['$1,234.50'] } },
        ],
        hiddenRows: [3, 5, 6],
      });

      // clearing the filters shows the rows they hid, and only those
      await page.evaluate(() => {
        const wb = (window as any).__spindle.workbook;
        wb.clearAllFilters(wb.getData().sheets[1].id);
      });
      await expect
        .poll(async () => (await dumpWorkbook(page, 12, 8))[1].filter.hiddenRows)
        .toEqual([9]);
    });

    test('S-FLT-05 Download writes the filter, its criteria and the rows it hides, and opening that file again gives the same state', async ({
      page,
    }) => {
      const first = await dumpWorkbook(page, 12, 8);
      await page.getByRole('button', { name: 'Download', exact: true }).click();
      const saved = await captureDownload(page, () => page.getByText(/Microsoft Excel/).click());
      const zip = await JSZip.loadAsync(saved.bytes);
      const xml = async (n: number) => zip.file(`xl/worksheets/sheet${n}.xml`)!.async('string');
      const one = await xml(1);
      expect(one).toContain('<autoFilter ref="A1:D6">');
      expect(one).toContain('<filter val="North"/>');
      expect(one).toContain('<customFilter operator="greaterThan" val="4"/>');
      expect(one).toContain('<sortState');
      // (the rows the filters hide are hidden rows of the file, as Excel writes a filtered sheet)
      expect(one.match(/<row r="[456]"[^>]*hidden="1"/g)).toHaveLength(3);
      const five = await xml(5);
      expect(five).toContain('<filter val="1.50"/>');
      expect(five.match(/<row r="[356]"[^>]*hidden="1"/g)).toHaveLength(3);
      const two = await xml(2);
      expect(two).toContain('<customFilter val="A*"/>');
      expect(two).toContain('<customFilters and="1">');

      await sheet.goto(OPEN_QUERY);
      await openViaChooser(
        page,
        OPEN,
        asUpload(saved, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
      );
      await expect
        .poll(async () => (await dumpWorkbook(page, 12, 8)).map((s) => s.filter.hiddenRows), {
          timeout: 60_000,
        })
        .toEqual(first.map((s) => s.filter.hiddenRows));
      const again = await dumpWorkbook(page, 12, 8);
      // (the colour filter has no style to point to and is not written: the one column of the file that does not come back)
      expect(again.map((s) => s.filter.range)).toEqual(first.map((s) => s.filter.range));
      expect(again[0].filter).toEqual(first[0].filter);
      expect(again[1].filter).toEqual(first[1].filter);
      expect(again[3].filter).toEqual(first[3].filter);
      expect(again[4].filter).toEqual(first[4].filter);
      expect(again[2].filter.columns.map((c) => c.column)).toEqual(['B', 'C', 'D', 'F', 'G']);
    });
  });

  test.describe('a workbook with links', () => {
    test.beforeEach(async ({ page }) => {
      await openViaChooser(page, OPEN, LINKS_XLSX);
      await expect
        .poll(async () => (await dumpWorkbook(page, 24, 3)).length, { timeout: 60_000 })
        .toBe(2);
    });

    const selection = (page: Page) => sheet.canvas.getAttribute('data-selection');
    const linkBar = (page: Page) => page.getByTestId('link-bar');

    test('S-LNK-02 the file gives its links as links and its unsafe targets as text; a link bar tells where the selected cell goes and its tooltip', async ({
      page,
    }) => {
      const [links] = await dumpWorkbook(page, 24, 3);
      const link = (row: number) => links.cells[`B${row}`]?.hyperlink;
      expect(link(2)).toEqual({
        url: 'https://example.com/spindle-fixture',
        tooltip: 'fixture link',
      });
      expect(link(3)).toEqual({
        url: 'mailto:someone@example.com?subject=Fixture',
        tooltip: 'fixture link',
      });
      expect(link(4)).toEqual({ location: 'Links!A1', tooltip: 'fixture link' });
      expect(link(6)).toBe('tel:+4930123456');
      expect(link(15)).toMatchObject({ url: 'https://example.com/formula' });
      expect(links.cells.B15.formula).toBe('=A15&" link"');
      // javascript:, file:, a relative path, a leading space, a tab, mixed case, a percent-encoded scheme, data: and an over-long address are text
      for (const row of [5, 7, 8, 9, 10, 11, 12, 13, 14]) {
        expect(link(row), `B${row}`).toBeUndefined();
        expect(links.cells[`B${row}`].value).toMatch(/ link$/);
      }
      // the link bar shows the target and the tooltip of the selected cell, and is not there for a cell that has no link
      await sheet.select(1, 1);
      await expect(linkBar(page)).toBeVisible();
      await expect(linkBar(page).getByTestId('link-bar-tooltip')).toHaveText('fixture link');
      await expect(page.getByTestId('link-bar-follow')).toHaveAccessibleName(
        'Open https://example.com/spindle-fixture'
      );
      // (the ids carry the editor's own prefix: the button is described by the tooltip element that is there)
      const tooltipId = await linkBar(page).getByTestId('link-bar-tooltip').getAttribute('id');
      expect(tooltipId).toMatch(/-tooltip$/);
      await expect(page.getByTestId('link-bar-follow')).toHaveAttribute(
        'aria-describedby',
        tooltipId as string
      );
      await sheet.select(4, 1);
      await expect(linkBar(page)).toHaveCount(0);
    });

    test('S-LNK-03 a click with Ctrl or Cmd on an internal link moves the selection, and the link bar button does the same @smoke', async ({
      page,
    }) => {
      // B4 goes to Links!A1
      await sheet.clickCell(3, 1, { modifiers: ['Control'] });
      await expect.poll(() => selection(page)).toBe('A1');
      // B16 goes to Targets!B2, on the other sheet: the button of the link bar
      await sheet.select(15, 1);
      await page.getByTestId('link-bar-follow').click();
      await expect.poll(() => activeSheetName(page)).toBe('Targets');
      await expect.poll(() => selection(page)).toBe('B2');
    });

    test('S-LNK-04 Alt+Enter follows the link of the active cell from the keyboard: a cell, and a name on another sheet', async ({
      page,
    }) => {
      await sheet.select(3, 1);
      await page.keyboard.press('Alt+Enter');
      await expect.poll(() => selection(page)).toBe('A1');
      // B17 goes to the name Total (Targets!$B$2)
      await sheet.select(16, 1);
      await page.keyboard.press('Alt+Enter');
      await expect.poll(() => activeSheetName(page)).toBe('Targets');
      await expect.poll(() => selection(page)).toBe('B2');
    });

    test('S-LNK-06 a link to a sheet or a name that is not there says so in the link bar, and the selection stays', async ({
      page,
    }) => {
      // B18 goes to a sheet that is not there, B19 to a name that is not
      await sheet.select(17, 1);
      await page.keyboard.press('Alt+Enter');
      await expect(page.getByTestId('link-bar-message')).toHaveText(
        'The sheet "Nowhere" is not in this workbook.'
      );
      await expect.poll(() => selection(page)).toBe('B18');
      await sheet.select(18, 1);
      await page.keyboard.press('Alt+Enter');
      await expect(page.getByTestId('link-bar-message')).toContainText(
        '"NoSuchName" is not a cell, a range or a name of this workbook.'
      );
      await expect.poll(() => selection(page)).toBe('B19');
      expect(await activeSheetName(page)).toBe('Links');
    });

    test('S-LNK-05 an external link opens through an anchor with rel noopener noreferrer in a new tab, mailto and tel leave the page where it is, and nothing else is opened', async ({
      page,
    }) => {
      await page.evaluate(() => {
        const clicked: Array<{ href: string; rel: string; target: string }> = [];
        (window as any).__clicked = clicked;
        HTMLAnchorElement.prototype.click = function (this: HTMLAnchorElement) {
          clicked.push({ href: this.href, rel: this.rel, target: this.target });
        };
      });
      const clicked = () => page.evaluate(() => (window as any).__clicked);
      await sheet.select(1, 1);
      await page.keyboard.press('Alt+Enter');
      await expect.poll(clicked).toEqual([
        {
          href: 'https://example.com/spindle-fixture',
          rel: 'noopener noreferrer',
          target: '_blank',
        },
      ]);
      await sheet.select(2, 1);
      await page.keyboard.press('Alt+Enter');
      await expect.poll(async () => (await clicked()).length).toBe(2);
      expect((await clicked())[1]).toMatchObject({ rel: 'noopener noreferrer', target: '' });
      expect((await clicked())[1].href).toMatch(/^mailto:/);
      // the cells whose targets were refused have no link: Alt+Enter there opens nothing
      for (const row of [4, 6, 7, 8, 9, 10, 11, 12, 13]) {
        await sheet.select(row, 1);
        await page.keyboard.press('Alt+Enter');
      }
      await expect(linkBar(page)).toHaveCount(0);
      expect(await clicked()).toHaveLength(2);
    });
  });
});
