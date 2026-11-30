import JSZip from 'jszip';
import { exportXlsx } from './writer';
import { importXlsx } from './reader';
import type { SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';

// Sheet and workbook properties the writer puts in the file (S7), each only in the range ECMA-376 and Excel allow.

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

  it('opens on the first visible sheet when the active one is hidden, and on sheet 0 when every sheet is hidden', async () => {
    const hidden = (n: string) => sheet(n, { visibility: 'hidden' });
    expect(await part(await exportXlsx({ sheets: [hidden('A'), sheet('B'), sheet('C')], activeSheetIndex: 0 }), 'xl/workbook.xml')).toContain('activeTab="1"');
    expect(await part(await exportXlsx({ sheets: [sheet('A'), hidden('B')], activeSheetIndex: 1 }), 'xl/workbook.xml')).toContain('activeTab="0"');
    expect(await part(await exportXlsx({ sheets: [hidden('A'), sheet('B', { visibility: 'veryHidden' })], activeSheetIndex: 1 }), 'xl/workbook.xml')).toContain('activeTab="0"');
    expect(await part(await exportXlsx({ sheets: [sheet('A'), sheet('B')], activeSheetIndex: 1 }), 'xl/workbook.xml')).toContain('activeTab="1"');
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
    expect((await part(hostile, 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0]).toBe('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
  });

  it('asks Excel to recalculate on open in every file, unless the settings say fullCalcOnLoad false', async () => {
    const calcPr = async (calc: Parameters<typeof exportXlsx>[0]['calc']) => (await part(await exportXlsx({ sheets: [sheet('A')], calc }), 'xl/workbook.xml')).match(/<calcPr[^>]*\/>/)![0];
    expect(await calcPr(undefined)).toBe('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
    expect(await calcPr({ fullCalcOnLoad: true })).toBe('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
    expect(await calcPr({ calcMode: 'manual' })).toBe('<calcPr calcId="171027" calcMode="manual" fullCalcOnLoad="1"/>');
    expect(await calcPr({ fullCalcOnLoad: false })).toBe('<calcPr calcId="171027" fullCalcOnLoad="0"/>');
  });
});
