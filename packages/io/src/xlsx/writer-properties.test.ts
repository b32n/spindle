import JSZip from 'jszip';
import { exportXlsx as exportRaw } from './writer';
import { validateXlsxPackage, zipEntryDates } from './validate-package';
import { importXlsx } from './reader';
import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// Sheet and workbook properties the writer puts in the file (S7), each only in the range ECMA-376 and Excel allow.

/** Every package these tests write is checked structurally (validate-package.ts) as well as read back. */
const exportXlsx = async (input: Parameters<typeof exportRaw>[0]): Promise<Uint8Array> => {
  const bytes = await exportRaw(input);
  expect(await validateXlsxPackage(bytes)).toEqual([]);
  return bytes;
};
const sheet = (name: string, extra: Partial<SpreadsheetSheet> = {}): SpreadsheetSheet => ({ name, cells: new Map([['0:0', { value: name }]]), ...extra });
const part = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');

describe('exportXlsx: sheet state, tab colour and view', () => {
  it('writes state, tab colour, zoom, hidden grid lines and right-to-left, and the reader gets them back', async () => {
    const bytes = await exportXlsx({
      sheets: [
        sheet('A', { tabColor: '#FF8800', zoom: 150, showGridLines: false, rtl: true }),
        sheet('B', { visibility: 'hidden' }),
        sheet('C', { visibility: 'veryHidden' }),
      ],
    });
    const wb = await part(bytes, 'xl/workbook.xml');
    expect(wb).toMatch(/name="B"[^>]*state="hidden"/);
    expect(wb).toMatch(/name="C"[^>]*state="veryHidden"/);
    const a = await part(bytes, 'xl/worksheets/sheet1.xml');
    expect(a).toContain('<tabColor rgb="FFFF8800"/>');
    expect(a).toMatch(/<sheetView[^>]*zoomScale="150"/);
    expect(a).toMatch(/<sheetView[^>]*showGridLines="0"/);
    expect(a).toMatch(/<sheetView[^>]*rightToLeft="1"/);
    const back = await importXlsx(bytes);
    expect(back.sheets.map((s) => [s.visibility, s.tabColor, s.zoom, s.showGridLines, s.rtl])).toEqual([
      [undefined, '#ff8800', 150, false, true],
      ['hidden', undefined, undefined, undefined, undefined],
      ['veryHidden', undefined, undefined, undefined, undefined],
    ]);
  });

  it('keeps a frozen pane next to the other view properties', async () => {
    const bytes = await exportXlsx({ sheets: [sheet('A', { frozenRows: 1, frozenCols: 2, zoom: 80 })] });
    const xml = await part(bytes, 'xl/worksheets/sheet1.xml');
    expect(xml).toMatch(/<sheetView[^>]*zoomScale="80"/);
    expect(xml).toMatch(/<pane[^>]*state="frozen"/);
    const back = (await importXlsx(bytes)).sheets[0];
    expect([back.frozenRows, back.frozenCols, back.zoom]).toEqual([1, 2, 80]);
  });

  it.each([NaN, Infinity, -1, 0, 9, 401, 1e9, 99.4 + 0.2])('does not write the zoom %s outside Excel\'s 10 to 400 (and 100 is the default)', async (zoom) => {
    const xml = await part(await exportXlsx({ sheets: [sheet('A', { zoom })] }), 'xl/worksheets/sheet1.xml');
    expect(xml).not.toContain('zoomScale');
  });

  it.each(['red', '#fff', '#12345', '#1234567', 'url(x)', '#gggggg', '', '#00b050"/><evil'])('does not write the tab colour %j', async (tabColor) => {
    const xml = await part(await exportXlsx({ sheets: [sheet('A', { tabColor })] }), 'xl/worksheets/sheet1.xml');
    expect(xml).not.toContain('tabColor');
    expect(xml).not.toContain('evil');
  });

  it.each(['visible', 'Hidden', 'collapsed', '__proto__', ''])('does not write the state %j', async (visibility) => {
    const wb = await part(await exportXlsx({ sheets: [sheet('A'), sheet('B', { visibility: visibility as never })] }), 'xl/workbook.xml');
    expect(wb).not.toMatch(/state="(?:hidden|veryHidden|collapsed|Hidden)"/);
  });

  it('opens on the first visible sheet when the active one is hidden', async () => {
    const hidden = (n: string) => sheet(n, { visibility: 'hidden' });
    expect(await part(await exportXlsx({ sheets: [hidden('A'), sheet('B'), sheet('C')], activeSheetIndex: 0 }), 'xl/workbook.xml')).toContain('activeTab="1"');
    expect(await part(await exportXlsx({ sheets: [sheet('A'), hidden('B')], activeSheetIndex: 1 }), 'xl/workbook.xml')).toContain('activeTab="0"');
    expect(await part(await exportXlsx({ sheets: [sheet('A'), sheet('B')], activeSheetIndex: 1 }), 'xl/workbook.xml')).toContain('activeTab="1"');
  });

  it('shows the active sheet, and says so, when every sheet is hidden (a workbook with no visible sheet is one Excel refuses to show)', async () => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ sheets: [sheet('A', { visibility: 'hidden' }), sheet('B', { visibility: 'veryHidden' })], activeSheetIndex: 1, onWarning: (m) => warnings.push(m) });
    const wb = await part(bytes, 'xl/workbook.xml');
    expect(wb).toContain('activeTab="1"');
    expect(wb).toMatch(/name="A"[^>]*state="hidden"/);
    expect(wb).not.toMatch(/name="B"[^>]*state=/);
    expect(warnings).toEqual(['The sheet "B" is shown in the file: a workbook has at least one sheet that is not hidden.']);
    const back = await importXlsx(bytes);
    expect(back.sheets.map((s) => s.visibility)).toEqual(['hidden', undefined]);
    expect(back.activeSheetIndex).toBe(1);
    // with no index given the first sheet is the one shown
    expect(await part(await exportXlsx({ sheets: [sheet('A', { visibility: 'hidden' }), sheet('B', { visibility: 'hidden' })] }), 'xl/workbook.xml')).toMatch(/activeTab="0"[\s\S]*name="A" sheetId="1" r:id="rId1"\/>/);
  });

  it('selects the tab of the active sheet and no other (two selected tabs open as a group)', async () => {
    const tabs = async (bytes: Uint8Array): Promise<boolean[]> => Promise.all([1, 2, 3].map(async (n) => (await part(bytes, `xl/worksheets/sheet${n}.xml`)).includes('tabSelected="1"')));
    expect(await tabs(await exportXlsx({ sheets: [sheet('A'), sheet('B'), sheet('C')], activeSheetIndex: 2 }))).toEqual([false, false, true]);
    expect(await tabs(await exportXlsx({ sheets: [sheet('A', { visibility: 'hidden' }), sheet('B'), sheet('C')], activeSheetIndex: 0 }))).toEqual([false, true, false]);
  });
});

describe('exportXlsx: what the package says about itself (docProps)', () => {
  it('names Spindle as the application, never Microsoft Excel, and writes the dates only the caller gives', async () => {
    const bytes = await exportXlsx({ sheets: [sheet('A'), sheet('B')] });
    const app = await part(bytes, 'docProps/app.xml');
    expect(app).toContain('<Application>Spindle</Application>');
    expect(app).not.toMatch(/Microsoft Excel|AppVersion/);
    expect(app).toContain('<vt:lpstr>A</vt:lpstr><vt:lpstr>B</vt:lpstr>');
    expect(await part(bytes, 'docProps/core.xml')).not.toMatch(/created|modified/);
    const dated = await exportXlsx({ sheets: [sheet('A')], metadata: { title: 'T & <t>', creator: 'Ann', created: new Date('2024-02-03T04:05:06.789Z'), modified: new Date('2025-01-02T03:04:05Z'), application: 'Spindle Sheets', appVersion: '1.2' } });
    const core = await part(dated, 'docProps/core.xml');
    expect(core).toContain('<dc:title>T &amp; &lt;t&gt;</dc:title>');
    expect(core).toContain('<dcterms:created xsi:type="dcterms:W3CDTF">2024-02-03T04:05:06Z</dcterms:created>');
    expect(core).toContain('<dcterms:modified xsi:type="dcterms:W3CDTF">2025-01-02T03:04:05Z</dcterms:modified>');
    const dApp = await part(dated, 'docProps/app.xml');
    expect(dApp).toContain('<Application>Spindle Sheets</Application>');
    expect(dApp).toContain('<AppVersion>1.2</AppVersion>');
  });

  it('gives the same bytes for the same workbook (no clock is read), with one date on every zip entry', async () => {
    const input = { sheets: [sheet('A', { threads: [{ row: 0, col: 0, kind: 'threaded' as const, comments: [{ author: 'Ann', text: 'q' }, { author: 'Bob', text: 'a' }] }] })], metadata: { creator: 'x' } };
    const first = await exportXlsx(input);
    const second = await exportXlsx(input);
    expect(Buffer.from(second).equals(Buffer.from(first))).toBe(true);
    expect([...zipEntryDates(first)]).toHaveLength(1);
  });

  it('is a package the validator refuses when it claims to be written by Excel', async () => {
    const bytes = await exportRaw({ sheets: [sheet('A')], metadata: { application: 'Microsoft Excel' } });
    expect(await validateXlsxPackage(bytes)).toEqual(['docProps/app.xml says the package was written by Microsoft Excel']);
  });
});

describe('exportXlsx: the date system and the calculation settings', () => {
  it('writes date1904 and leaves the serials as they are', async () => {
    const input = { sheets: [sheet('A', { cells: new Map([['0:0', { value: 0 }], ['1:0', { value: 46000 }]]) })], date1904: true };
    const bytes = await exportXlsx(input);
    expect(await part(bytes, 'xl/workbook.xml')).toMatch(/<workbookPr[^>]*date1904="1"/);
    const xml = await part(bytes, 'xl/worksheets/sheet1.xml');
    expect(xml).toMatch(/<c r="A1"[^>]*><v>0<\/v>/);
    expect(xml).toMatch(/<c r="A2"[^>]*><v>46000<\/v>/);
    const back = await importXlsx(bytes);
    expect(back.workbook?.date1904).toBe(true);
    expect([back.sheets[0].cells.get('0:0')?.value, back.sheets[0].cells.get('1:0')?.value]).toEqual([0, 46000]);
    expect(await part(await exportXlsx({ sheets: [sheet('A')] }), 'xl/workbook.xml')).not.toContain('date1904');
    expect(await part(await exportXlsx({ sheets: [sheet('A')], date1904: false }), 'xl/workbook.xml')).not.toContain('date1904');
  });

  it('writes the calculation settings in their ranges and nothing else', async () => {
    const bytes = await exportXlsx({ sheets: [sheet('A')], calc: { calcMode: 'manual', iterate: true, iterateCount: 25, iterateDelta: 0.01, refMode: 'R1C1', fullCalcOnLoad: true } });
    const calc = (await part(bytes, 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0];
    expect(calc).toContain('calcMode="manual"');
    expect(calc).toContain('iterate="1"');
    expect(calc).toContain('iterateCount="25"');
    expect(calc).toContain('iterateDelta="0.01"');
    expect(calc).toContain('refMode="R1C1"');
    expect(calc).toContain('fullCalcOnLoad="1"');
    const back = (await importXlsx(bytes)).workbook?.calc;
    expect(back).toMatchObject({ calcMode: 'manual', iterate: true, iterateCount: 25, iterateDelta: 0.01, refMode: 'R1C1', fullCalcOnLoad: true });
    const hostile = await exportXlsx({ sheets: [sheet('A')], calc: { calcMode: 'x', iterateCount: 1e12, iterateDelta: -1, refMode: 'Z' } as never });
    expect((await part(hostile, 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0]).toBe('<calcPr calcId="171027"/>');
  });

  it('writes fullCalcOnLoad as the model has it, and otherwise only for a workbook with formulas the engine could not compute, never in manual mode', async () => {
    const cachedOnly = new Map([['0:0', { value: 7, formula: 'FUTURE(1)', cachedOnly: true as const }]]);
    const plain = new Map([['0:0', { value: 7, formula: 'SUM(1,2)' }]]);
    const calcPr = async (calc: Parameters<typeof exportXlsx>[0]['calc'], cells = new Map<string, never>() as unknown as Map<string, never>) =>
      (await part(await exportXlsx({ sheets: [sheet('A', { cells: cells as never })], calc }), 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0];
    // an explicit value is written exactly, with or without such formulas
    expect(await calcPr({ fullCalcOnLoad: true })).toBe('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
    expect(await calcPr({ fullCalcOnLoad: false })).toBe('<calcPr calcId="171027" fullCalcOnLoad="0"/>');
    expect(await calcPr({ fullCalcOnLoad: false }, cachedOnly as never)).toBe('<calcPr calcId="171027" fullCalcOnLoad="0"/>');
    expect(await calcPr({ calcMode: 'manual', fullCalcOnLoad: true })).toBe('<calcPr calcId="171027" calcMode="manual" fullCalcOnLoad="1"/>');
    // nothing said, plain workbook: nothing is written
    expect(await calcPr(undefined)).toBe('<calcPr calcId="171027"/>');
    expect(await calcPr(undefined, plain as never)).toBe('<calcPr calcId="171027"/>');
    expect(await calcPr({ calcMode: 'auto' }, plain as never)).toBe('<calcPr calcId="171027" calcMode="auto"/>');
    // nothing said, formulas the engine could not compute: the program that opens the file calculates
    expect(await calcPr(undefined, cachedOnly as never)).toBe('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
    expect(await calcPr({ calcMode: 'auto' }, cachedOnly as never)).toBe('<calcPr calcId="171027" calcMode="auto" fullCalcOnLoad="1"/>');
    // manual mode is never overridden
    expect(await calcPr({ calcMode: 'manual' }, cachedOnly as never)).toBe('<calcPr calcId="171027" calcMode="manual"/>');
    // a cell without a formula that is marked cached-only does not count; a cached-only formula on a later sheet does
    const marked = new Map([['0:0', { value: 7, cachedOnly: true as const }]]);
    expect(await calcPr(undefined, marked as never)).toBe('<calcPr calcId="171027"/>');
    const two = await exportXlsx({ sheets: [sheet('A'), sheet('B', { cells: cachedOnly as never })] });
    expect((await part(two, 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0]).toBe('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
  });

  it('re-exporting what was read gives the same workbook.xml byte for byte, and the same settings', async () => {
    const cells = new Map([['0:0', { value: 7, formula: 'FUTURE(1)', cachedOnly: true as const }]]);
    for (const calc of [undefined, { fullCalcOnLoad: true }, { fullCalcOnLoad: false }, { calcMode: 'manual' as const }]) {
      const first = await exportXlsx({ sheets: [sheet('A', { cells })], calc });
      const read = await importXlsx(first);
      const second = await exportXlsx({ sheets: [sheet('A', { cells })], calc: read.workbook?.calc });
      expect(await part(second, 'xl/workbook.xml')).toBe(await part(first, 'xl/workbook.xml'));
      // (a file that said nothing reads back saying nothing: the recalculation it asks for is not a setting)
      expect(read.workbook?.calc.fullCalcOnLoad).toBe(calc?.fullCalcOnLoad ?? (calc === undefined ? true : undefined));
    }
  });
});
