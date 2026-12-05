import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { exportSheetNames, renameSheetsInFormulaText } from './xlsx-sheet-names';
import { WorkbookImpl } from '../workbook';
import type { WorkbookData } from '../types';

jest.setTimeout(60000);

// The model keeps the names as typed; the file format allows fewer. The export never throws for a name: it gives each sheet a name that
// fits (and says so), and the formulas of the file use the names the file has.

describe('exportSheetNames', () => {
  it('keeps a name that fits and reports nothing', () => {
    expect(exportSheetNames(['Sheet1', 'Data (2)', 'a b'])).toEqual({ names: ['Sheet1', 'Data (2)', 'a b'], renamed: [] });
  });

  it.each([
    ['a:b', 'a_b'],
    ['[x]', '_x_'],
    ['a*b?c/d\\e', 'a_b_c_d_e'],
    ['', 'Sheet'],
    ['   ', 'Sheet'],
    ["'q", 'q'],
    ["q'", 'q'],
    ["'''", 'Sheet'],
    ["'  '", 'Sheet'],
    ['History', 'History_'],
    ['HISTORY', 'HISTORY_'],
    ['x'.repeat(40), 'x'.repeat(31)],
    [`${'y'.repeat(30)}'zzz`, 'y'.repeat(30)], // cut so that an apostrophe ends the name: taken off again
  ])('%j becomes %j', (from, to) => {
    expect(exportSheetNames([from]).names).toEqual([to]);
  });

  it('makes twins apart in both foldings, within 31 characters', () => {
    const long = 'a'.repeat(31);
    expect(exportSheetNames([long, long.toUpperCase(), `${long}b`]).names).toEqual([long, `${'A'.repeat(27)} (2)`, `${'a'.repeat(27)} (3)`]);
    // names that differ in the model but are one name once cleaned
    expect(exportSheetNames(['a:b', 'a_b', 'A_B']).names).toEqual(['a_b', 'a_b (2)', 'A_B (3)']);
    // Excel compares by upper-casing and readers that lower-case names by lower-casing: both are kept apart
    const { names } = exportSheetNames(['İ', 'i̇', 'ß', 'SS', 'σ', 'ς']);
    expect(new Set(names.map((n) => n.toUpperCase())).size).toBe(names.length);
    expect(new Set(names.map((n) => n.toLowerCase())).size).toBe(names.length);
    expect(names[0]).toBe('İ');
    expect(names[1]).toBe('i̇ (2)');
  });

  it('reports each change with the model name', () => {
    expect(exportSheetNames(['ok', 'a:b']).renamed).toEqual([{ from: 'a:b', to: 'a_b' }]);
  });

  it('never splits a surrogate pair when it cuts', () => {
    const name = `${'a'.repeat(30)}😀`; // 32 units: the cut at 31 falls between the halves
    const [out] = exportSheetNames([name]).names;
    expect(out).toBe('a'.repeat(30));
  });
});

describe('renameSheetsInFormulaText', () => {
  const renames = new Map([
    ['A*B', 'a_b'],
    ['MY SHEET', 'My_Sheet'],
  ]);
  it('rewrites the sheet prefixes that name a renamed sheet and nothing else', () => {
    expect(renameSheetsInFormulaText("='a*b'!A1+'My Sheet'!B2", renames)).toBe('=a_b!A1+My_Sheet!B2');
    expect(renameSheetsInFormulaText("SUM('a*b'!A1:B2)", renames)).toBe('SUM(a_b!A1:B2)');
    expect(renameSheetsInFormulaText("='A*B'!A1 & \"'a*b'!A1\"", renames)).toBe('=a_b!A1 & "\'a*b\'!A1"');
    expect(renameSheetsInFormulaText("='Other'!A1+A1", renames)).toBe("='Other'!A1+A1");
    // a 3D span: each end by its own name
    expect(renameSheetsInFormulaText("=SUM('a*b:Other'!A1)", renames)).toBe('=SUM(a_b:Other!A1)');
    expect(renameSheetsInFormulaText("=SUM('Other:a*b'!A1)", renames)).toBe('=SUM(Other:a_b!A1)');
    // a name that must stay quoted after the rename
    expect(renameSheetsInFormulaText("='a*b'!A1", new Map([['A*B', 'a b']]))).toBe("='a b'!A1");
    // an external workbook's sheet is not ours
    expect(renameSheetsInFormulaText("=[1]'a*b'!A1", renames)).toBe("=[1]'a*b'!A1");
    // nothing to do
    expect(renameSheetsInFormulaText("='a*b'!A1", new Map())).toBe("='a*b'!A1");
    expect(renameSheetsInFormulaText('=1+2', renames)).toBe('=1+2');
    expect(renameSheetsInFormulaText("'a*b'!A1", renames)).toBe('a_b!A1'); // without the =
  });
});

describe('the export of sheet names', () => {
  const names = (bytes: Uint8Array): Promise<string[]> =>
    JSZip.loadAsync(bytes)
      .then((zip) => zip.file('xl/workbook.xml')!.async('string'))
      .then((xml) => [...xml.matchAll(/<sheet [^>]*?name="([^"]*)"/g)].map((m) => m[1].replace(/&apos;/g, "'").replace(/&amp;/g, '&')));

  /** A workbook whose sheets have exactly these names (set through the data: the editor's own calls would repair or refuse some). */
  function bookWith(sheetNames: string[]): WorkbookImpl {
    const wb = new WorkbookImpl('w', 'W');
    const data = JSON.parse(JSON.stringify(wb.getData())) as WorkbookData;
    data.sheets = sheetNames.map((name, i) => ({ ...data.sheets[0], id: `s${i}`, name }));
    wb.setData(data);
    return wb;
  }

  it.each([
    ['31-character twins', ['a'.repeat(31), 'a'.repeat(31)], ['a'.repeat(31), `${'a'.repeat(27)} (2)`]],
    ['a colon', ['a*b'], ['a_b']],
    ['an empty name', [''], ['Sheet']],
    ['a blank name', ['   '], ['Sheet']],
    ['an apostrophe', ["'q"], ['q']],
    ['History', ['History'], ['History_']],
    ['names equal only when lower-cased or only when upper-cased', ['İ', 'i̇', 'ß', 'SS'], ['İ', 'i̇ (2)', 'ß', 'SS (2)']],
  ])('%s: exports without throwing, says so, and reads back', async (_label, model, expected) => {
    const wb = bookWith(model);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(await names(bytes)).toEqual(expected);
    // the workbook in the editor keeps its names (the model's own repair of twins applies: the later one is suffixed there already)
    const kept = wb.getSheetNames();
    expect(kept).toHaveLength(model.length);
    expect(warnings).toHaveLength(kept.filter((n, i) => n !== expected[i]).length);
    expect(warnings.every((w) => w.includes('in the file'))).toBe(true);
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.getSheetNames()).toEqual(expected);
  });

  it('formulas of the file use the names the file has, and the values survive the round trip', async () => {
    const wb = bookWith(['Main', 'a*b', 'it\'s', 'x'.repeat(40)]);
    const [main, colon, quote, long] = ['s0', 's1', 's2', 's3'];
    wb.setCellValue(colon, 0, 0, 5);
    wb.setCellValue(quote, 0, 0, 6);
    wb.setCellValue(long, 0, 0, 7);
    wb.setFormula(main, 0, 0, "='a*b'!A1+'it''s'!A1");
    wb.setFormula(main, 1, 0, `='${'x'.repeat(40)}'!A1`);
    wb.setFormula(main, 2, 0, "=SUM('a*b:it''s'!A1)");
    expect(wb.getCell(main, 0, 0)?.value).toBe(11);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(await names(bytes)).toEqual(['Main', 'a_b', "it's", 'x'.repeat(31)]);
    expect(warnings).toHaveLength(2);
    const sheet1 = await JSZip.loadAsync(bytes)
      .then((zip) => zip.file('xl/worksheets/sheet1.xml')!.async('string'))
      .then((xml) => xml.replace(/&apos;/g, "'"));
    expect(sheet1).toContain("<f>a_b!A1+'it''s'!A1</f>");
    expect(sheet1).toContain(`<f>${'x'.repeat(31)}!A1</f>`);
    expect(sheet1).toContain("<f>SUM('a_b:it''s'!A1)</f>");
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back, { recalculateOnLoad: true });
    expect(back.getCell(back.getSheetIdByName('Main'), 0, 0)?.value).toBe(11);
    expect(back.getCell(back.getSheetIdByName('Main'), 1, 0)?.value).toBe(7);
    expect(back.getCell(back.getSheetIdByName('Main'), 0, 0)?.formula).toBe("=a_b!A1+'it''s'!A1");
    // the second export is stable: nothing is renamed again
    const second: string[] = [];
    await exportToXlsx(back, { onWarning: (m) => second.push(m) });
    expect(second).toEqual([]);
  });

  it('names each sheet the same way in workbook.xml and in the formulas that point at it, whatever the names the model holds', async () => {
    // names that meet only once cleaned or in the lower-casing, hold forbidden characters, apostrophes, or are too long: sheet i holds the number i + 1, the first sheet points at each other sheet
    const model = ['Main', 'a*b', 'A_B', 'ß', 'İ', 'i̇', "o'k", 'History', 'x'.repeat(40), 'x'.repeat(31), 'x'.repeat(33), 'q?r\\s', '   '];
    const wb = bookWith(model);
    model.forEach((_, i) => {
      if (i > 0) wb.setCellValue(`s${i}`, 0, 0, i + 1);
    });
    model.forEach((name, i) => {
      if (i > 0) wb.setFormula('s0', i, 0, `='${name.replace(/'/g, "''")}'!A1`);
    });
    const bytes = await exportToXlsx(wb);
    const fileNames = await names(bytes);
    expect(fileNames).toHaveLength(model.length);
    const zip = await JSZip.loadAsync(bytes);
    const sheet1 = (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace(/&apos;/g, "'");
    const formulas = [...sheet1.matchAll(/<c r="A(\d+)"[^>]*><f>([^<]*)<\/f>/g)].map((m) => [Number(m[1]) - 1, m[2]] as const);
    expect(formulas).toHaveLength(model.length - 1);
    for (const [index, formula] of formulas) {
      // the sheet a formula names is, by the file's own names, the sheet it was written for
      const named = /^(?:'((?:[^']|'')+)'|([^!']+))!A1$/.exec(formula);
      const used = (named?.[1] ?? named?.[2] ?? '').replace(/''/g, "'");
      expect(used).toBe(fileNames[index]);
    }
    // and the formulas still reach the values the sheets hold
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back, { recalculateOnLoad: true });
    model.forEach((_, i) => {
      if (i > 0) expect(back.getCell(back.getSheetIdByName(fileNames[0]), i, 0)?.value).toBe(i + 1);
    });
  });

  it('counts the renames past the first 20', async () => {
    const wb = bookWith(Array.from({ length: 23 }, (_, i) => `a:${i}`));
    const warnings: string[] = [];
    await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings).toHaveLength(21);
    expect(warnings[20]).toBe('3 more sheets were renamed in the file in the same way.');
  });
});
