import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx, inspectXlsx } from './xlsx';
import { WorkbookImpl } from '../workbook';

const read = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');

function book(): { wb: WorkbookImpl; one: string; two: string } {
  const wb = new WorkbookImpl('w', 'W');
  const one = wb.activeSheetId;
  const two = wb.addSheet('Data').id;
  wb.setCellValue(one, 0, 0, 10);
  wb.setCellValue(two, 0, 0, 5);
  return { wb, one, two };
}

describe('defined names through XLSX', () => {
  it('writes names, local names, hidden and commented names, print area and titles, and reads them back identically', async () => {
    const { wb, one, two } = book();
    wb.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1', comment: 'the total' });
    wb.addDefinedName({ name: 'Rate', refersTo: '0.05', hidden: true });
    wb.addDefinedName({ name: 'Local', refersTo: 'Data!$A$1:$B$2', scope: two });
    wb.addDefinedName({ name: 'Tax', refersTo: 'Sheet1!$A$1*Rate' });
    wb.setPrintArea(one, 'Sheet1!$A$1:$D$20');
    wb.setPrintTitles(two, 'Data!$1:$2,Data!$A:$A');
    wb.setFormula(one, 0, 3, '=Total+Rate');
    const bytes = await exportToXlsx(wb);
    const xml = await read(bytes, 'xl/workbook.xml');
    expect(xml).toContain('<definedName name="Total" comment="the total">Sheet1!$A$1</definedName>');
    expect(xml).toContain('<definedName name="Rate" hidden="1">0.05</definedName>');
    expect(xml).toContain('<definedName name="Local" localSheetId="1">Data!$A$1:$B$2</definedName>');
    expect(xml).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$D$20</definedName>');
    expect(xml).toContain('<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$1:$2,Data!$A:$A</definedName>');
    // the order of the schema: sheets, definedNames, calcPr
    expect(xml.indexOf('</sheets>')).toBeLessThan(xml.indexOf('<definedNames>'));

    const back = new WorkbookImpl('b', 'B');
    const { loss } = await importFromXlsx(bytes, back);
    expect(loss.items.map((i) => i.id)).toEqual([]);
    const ids = [...back.sheets.keys()];
    const named = (n: ReturnType<WorkbookImpl['getDefinedNames']>[number]) => ({ ...n, scope: n.scope === undefined ? undefined : ids.indexOf(n.scope) });
    expect(back.getDefinedNames().map(named)).toEqual(wb.getDefinedNames().map((n) => ({ ...n, scope: n.scope === undefined ? undefined : [...wb.sheets.keys()].indexOf(n.scope) })));
    expect(back.getCellCalculatedValue(ids[0], 0, 3)).toBe(10.05);
    expect(back.getPrintArea(ids[0])).toBe('Sheet1!$A$1:$D$20');
    expect(back.getPrintTitles(ids[1])).toBe('Data!$1:$2,Data!$A:$A');
  });

  it('names that use names, and a name the editor cannot calculate stays text and keeps the saved value of the formula that uses it', async () => {
    const { wb, one } = book();
    wb.addDefinedName({ name: 'Base', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Doubled', refersTo: 'Base*2' });
    wb.setFormula(one, 0, 2, '=Doubled');
    const bytes = await exportToXlsx(wb);
    const patched = await JSZip.loadAsync(bytes);
    const xml = await patched.file('xl/workbook.xml')!.async('string');
    patched.file('xl/workbook.xml', xml.replace('</definedNames>', '<definedName name="Odd">SUM(Table1[Col])</definedName><definedName name="UsesOdd">Odd+1</definedName></definedNames>'));
    const sheet = await patched.file('xl/worksheets/sheet1.xml')!.async('string');
    patched.file('xl/worksheets/sheet1.xml', sheet.replace('</sheetData>', '<row r="9"><c r="A9"><f>Odd+1</f><v>77</v></c><c r="B9"><f>UsesOdd</f><v>78</v></c><c r="C9"><f>Doubled+1</f><v>21</v></c></row></sheetData>'));
    const file = await patched.generateAsync({ type: 'uint8array' });
    const report = await inspectXlsx(file, { detail: 'full' });
    expect(report.items.find((i) => i.id === 'xlsx.definedNames')).toMatchObject({ count: 2, state: 'approximated' });
    expect(report.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')).toMatchObject({ count: 2 });
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(file, back);
    const sheetId = [...back.sheets.keys()][0];
    expect(back.getCellCalculatedValue(sheetId, 8, 0)).toBe(77);
    expect(back.getCellCalculatedValue(sheetId, 8, 1)).toBe(78);
    expect(back.getCellCalculatedValue(sheetId, 8, 2)).toBe(21);
    expect(back.getCell(sheetId, 8, 0)?.cachedOnly).toBe(true);
    expect(back.getCell(sheetId, 8, 2)?.cachedOnly).toBeUndefined();
    expect(back.getDefinedName('Odd')).toMatchObject({ refersTo: 'SUM(Table1[Col])', evaluable: false });
    // the text name is written back as it was
    expect(await read(await exportToXlsx(back), 'xl/workbook.xml')).toContain('<definedName name="Odd">SUM(Table1[Col])</definedName>');
  });

  it('a name with a relative reference stays text (never made absolute): it is reported, the formulas that use it keep their saved value, the file gets the text back', async () => {
    const { wb } = book();
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    const xml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file(
      'xl/workbook.xml',
      xml.replace(
        '</sheets>',
        '</sheets><definedNames><definedName name="Rel">Data!A1</definedName><definedName name="Half">Sheet1!$A1</definedName><definedName name="Col">Sheet1!A:A</definedName><definedName name="Abs">Sheet1!$A$1</definedName>' +
          '<definedName name="Dep">Rel*2</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!A1:B2</definedName></definedNames>'
      )
    );
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    zip.file(
      'xl/worksheets/sheet1.xml',
      sheet.replace('</sheetData>', '<row r="3"><c r="F3"><f>Rel+0</f><v>42</v></c><c r="G3"><f>Dep</f><v>43</v></c><c r="H3"><f>Abs+1</f><v>0</v></c></row></sheetData>')
    );
    const file = await zip.generateAsync({ type: 'uint8array' });
    const item = (await inspectXlsx(file)).items.find((i) => i.id === 'xlsx.definedNames');
    expect(item).toMatchObject({ count: 4, state: 'approximated' });
    expect(item?.effect).toContain('3 of those with a relative reference');
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(file, back);
    const id = [...back.sheets.keys()][0];
    expect(back.getDefinedName('Rel')).toMatchObject({ refersTo: 'Data!A1', evaluable: false });
    expect(back.getDefinedName('Half')).toMatchObject({ refersTo: 'Sheet1!$A1', evaluable: false });
    expect(back.getDefinedName('Col')).toMatchObject({ refersTo: 'Sheet1!A:A', evaluable: false });
    expect(back.getDefinedName('Abs')).toMatchObject({ refersTo: 'Sheet1!$A$1', evaluable: true });
    // (no formula reads the print area: how a program wrote it, `Sheet1!A1:B2`, is the absolute range, and not a loss)
    expect(back.getPrintArea(id)).toBe('Sheet1!$A$1:$B$2');
    // the saved values stay: a name made absolute would have given #VALUE!
    expect(back.getCellCalculatedValue(id, 2, 5)).toBe(42);
    expect(back.getCellCalculatedValue(id, 2, 6)).toBe(43);
    expect(back.getCell(id, 2, 5)?.cachedOnly).toBe(true);
    expect(back.getCell(id, 2, 6)?.cachedOnly).toBe(true);
    // a formula with an absolute name is calculated
    expect(back.getCell(id, 2, 7)?.cachedOnly).toBeUndefined();
    const out = await read(await exportToXlsx(back), 'xl/workbook.xml');
    expect(out).toContain('<definedName name="Rel">Data!A1</definedName>');
    expect(out).toContain('<definedName name="Half">Sheet1!$A1</definedName>');
    expect(out).toContain('<definedName name="Col">Sheet1!A:A</definedName>');
    expect(out).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$2</definedName>');
  });

  it('a print area and titles written in lower or upper case are kept once, as `_xlnm.Print_Area` / `_xlnm.Print_Titles`, and written back so', async () => {
    const { wb } = book();
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    const xml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file(
      'xl/workbook.xml',
      xml.replace(
        '</sheets>',
        '</sheets><definedNames><definedName name="_xlnm.print_area" localSheetId="0">Sheet1!$A$1:$B$2</definedName><definedName name="_XLNM.PRINT_TITLES" localSheetId="1">Data!$1:$1</definedName>' +
          '<definedName name="_XLNM.PRINT_AREA" localSheetId="0">Sheet1!$C$3</definedName></definedNames>'
      )
    );
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), back);
    const ids = [...back.sheets.keys()];
    expect(back.getPrintArea(ids[0])).toBe('Sheet1!$A$1:$B$2');
    expect(back.getPrintTitles(ids[1])).toBe('Data!$1:$1');
    expect(back.getDefinedNames().map((n) => n.name)).toEqual(['_xlnm.Print_Area', '_xlnm.Print_Titles']);
    const out = await read(await exportToXlsx(back), 'xl/workbook.xml');
    expect(out).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$2</definedName>');
    expect(out).toContain('<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$1:$1</definedName>');
    expect(out).not.toMatch(/print_area|PRINT_/);
  });

  it('refuses a relative reference typed in the name manager, with the reason', () => {
    const { wb } = book();
    expect(() => wb.addDefinedName({ name: 'Rel', refersTo: 'Sheet1!A1' })).toThrow(/relative reference/);
    expect(() => wb.addDefinedName({ name: 'Rel', refersTo: 'Sheet1!$A1:$B$2' })).toThrow(/relative reference/);
    expect(() => wb.addDefinedName({ name: 'Rel', refersTo: 'SUM(' })).toThrow(/cannot read/);
    expect(wb.addDefinedName({ name: 'Whole', refersTo: 'Sheet1!$A:$A' }).evaluable).toBe(true);
    expect(wb.addDefinedName({ name: 'Rows', refersTo: 'Sheet1!$1:$2' }).evaluable).toBe(true);
  });

  it('leaves out names the rules refuse: invalid, repeated, a built-in with no sheet; reports them as lost', async () => {
    const { wb } = book();
    const bytes = await exportToXlsx(wb);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file(
      'xl/workbook.xml',
      xml.replace(
        '</sheets>',
        '</sheets><definedNames><definedName name="Good">Sheet1!$A$1</definedName><definedName name="A1">Sheet1!$A$1</definedName><definedName name="good">Sheet1!$A$2</definedName><definedName name="_xlnm.Print_Area">Sheet1!$A$1</definedName><definedName name="1bad">1</definedName></definedNames>'
      )
    );
    const file = await zip.generateAsync({ type: 'uint8array' });
    const report = await inspectXlsx(file);
    expect(report.items.find((i) => i.id === 'xlsx.definedNames')).toMatchObject({ count: 4, state: 'lost' });
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(file, back);
    expect(back.getDefinedNames().map((n) => n.name)).toEqual(['Good']);
  });

  it('reports a name the file cannot hold through onWarning, and writes the others', async () => {
    const { wb } = book();
    wb.addDefinedName({ name: 'Fine', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Ctl', refersTo: '"a\u0001b"', comment: 'note\u0002' });
    wb.addDefinedName({ name: 'Note', refersTo: '1', comment: 'x\u0002' });
    const messages: string[] = [];
    const xml = await read(await exportToXlsx(wb, { onWarning: (m) => messages.push(m) }), 'xl/workbook.xml');
    expect(messages).toEqual([
      'The defined name "Ctl" is not in the file: what it refers to has a character the file format cannot hold.',
      'The defined name "Note" is written without its comment: its comment has a character the file format cannot hold.',
    ]);
    expect(xml).toContain('<definedName name="Fine">Sheet1!$A$1</definedName>');
    expect(xml).toContain('<definedName name="Note">1</definedName>');
    expect(xml).not.toContain('Ctl');
  });

  it('writes the sheet names the file has into the definitions (a name the file format does not allow is changed), and reads the names back', async () => {
    const { wb, one } = book();
    wb.renameSheet(one, 'a/b');
    wb.addDefinedName({ name: 'Colon', refersTo: "'a/b'!$A$1" });
    wb.addDefinedName({ name: 'Fine', refersTo: 'Data!$A$1' });
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings).toHaveLength(1);
    const xml = await read(bytes, 'xl/workbook.xml');
    expect(xml).toContain('<definedName name="Colon">a_b!$A$1</definedName>');
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(bytes, back);
    expect(back.getDefinedName('Colon')?.refersTo).toBe('a_b!$A$1');
    expect(back.getCellCalculatedValue(back.activeSheetId, 0, 0)).toBe(10);
  });

  it('leaves out a name local to a sheet that is not there, and keeps at most 20,000 names', async () => {
    const { wb } = book();
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    const xml = await zip.file('xl/workbook.xml')!.async('string');
    const many = Array.from({ length: 20_005 }, (_, i) => `<definedName name="n_${i}">1</definedName>`).join('');
    zip.file('xl/workbook.xml', xml.replace('</sheets>', `</sheets><definedNames><definedName name="Stray" localSheetId="7">1</definedName>${many}</definedNames>`));
    const back = new WorkbookImpl('b', 'B');
    await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), back);
    expect(back.getDefinedNames()).toHaveLength(20_000);
    expect(back.getDefinedName('Stray')).toBeUndefined();
  });

  it('a name that refers to a sheet the file does not have is read as #REF! and reported (a name that already was #REF! or refers to a sheet there is is not)', async () => {
    const { wb } = book();
    wb.addDefinedName({ name: 'Fine', refersTo: 'Data!$A$1' });
    wb.addDefinedName({ name: 'Already', refersTo: '#REF!' });
    const zip = await JSZip.loadAsync(await exportToXlsx(wb));
    const xml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', xml.replace('</definedNames>', '<definedName name="Gone">Nope!$A$1</definedName><definedName name="GoneLocal" localSheetId="0">Nope!$A$1:$B$2+1</definedName></definedNames>'));
    const back = new WorkbookImpl('b', 'B');
    const { loss } = await importFromXlsx(await zip.generateAsync({ type: 'uint8array' }), back);
    const items = loss.items.filter((i) => i.id === 'xlsx.definedNames');
    expect(items).toHaveLength(1);
    expect(items[0]).toMatchObject({ count: 2, state: 'approximated', where: ['Gone', 'GoneLocal'] });
    expect(items[0].effect).toMatch(/#REF!/);
    expect(back.getDefinedName('Gone')?.refersTo).toBe('#REF!');
    expect(back.getDefinedName('GoneLocal', [...back.sheets.keys()][0])?.refersTo).toBe('#REF!+1');
    const again = await read(await exportToXlsx(back), 'xl/workbook.xml');
    expect(again).toContain('<definedName name="Gone">#REF!</definedName>');
  });
});
