import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { multiCellDefinedNames, usesMultiCellName } from './xlsx-formulas';
import { WorkbookImpl } from '../workbook';

const read = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');

/** A file with `Data!B2:B6` = 2, 5, 5, 7, 9, the name `Col` = `Data!$B$2:$B$6`, and the given cells (the XML of the rows after row 2) on Sheet1. */
async function file(rows: string): Promise<Uint8Array> {
  const wb = new WorkbookImpl('w', 'W');
  const data = wb.addSheet('Data').id;
  [2, 5, 5, 7, 9].forEach((v, i) => wb.setCellValue(data, 1 + i, 1, v));
  const zip = await JSZip.loadAsync(await exportToXlsx(wb));
  const xml = await zip.file('xl/workbook.xml')!.async('string');
  zip.file('xl/workbook.xml', xml.replace('</sheets>', '</sheets><definedNames><definedName name="Col">Data!$B$2:$B$6</definedName></definedNames>'));
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  zip.file('xl/worksheets/sheet1.xml', sheet.includes('<sheetData/>') ? sheet.replace('<sheetData/>', `<sheetData>${rows}</sheetData>`) : sheet.replace('</sheetData>', `${rows}</sheetData>`));
  return zip.generateAsync({ type: 'uint8array' });
}

const c = (ref: string, f: string, v?: number | string) => `<c r="${ref}"><f>${f}</f>${v === undefined ? '' : `<v>${v}</v>`}</c>`;
const row3 = (...cells: string[]) => `<row r="3">${cells.join('')}</row>`;

async function open(bytes: Uint8Array, recalculateOnLoad = false) {
  const wb = new WorkbookImpl('b', 'B');
  const { loss } = await importFromXlsx(bytes, wb, { recalculateOnLoad });
  const [id, dataId] = [...wb.sheets.keys()];
  const pos = (ref: string): [number, number] => [Number(ref.slice(1)) - 1, ref.charCodeAt(0) - 65];
  return { wb, id, dataId, loss, at: (ref: string) => wb.getCellCalculatedValue(id, ...pos(ref)), cell: (ref: string) => wb.getCell(id, ...pos(ref)), pos };
}

describe('a formula that uses a multi-cell name inside a call keeps the saved value the engine would replace', () => {
  const repro = () => file(row3(c('E3', 'ROUND(INDEX(Col,0),0)', 5)));

  it('S8b: ROUND(Col,0) saved 5 is intersected on import (a legacy formula): calculated, shown with @, follows a precedent, written back as the file had it', async () => {
    const { wb, id, dataId, loss, at, cell } = await open(await file(row3(c('E3', 'ROUND(Col,0)', 5))), true);
    expect(cell('E3')).toMatchObject({ formula: '=ROUND(@Col,0)', value: 5 });
    expect(cell('E3')?.cachedOnly).toBeUndefined();
    expect(at('E3')).toBe(5); // Col in row 3 is Data!B3
    expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')).toBeUndefined();
    wb.setCellValue(dataId, 2, 1, 99);
    expect(wb.getCellCalculatedValue(id, 2, 4)).toBe(99);
    expect(await read(await exportToXlsx(wb), 'xl/worksheets/sheet1.xml')).toMatch(/<f>ROUND\(Col,0\)<\/f>/);
  });

  it('the S8 comparison with the saved value stays as the net for what the rule does not reach: a name inside an array parameter or a call result', async () => {
    // saved 5 where the engine says 28 (sum of the column): SUMPRODUCT takes the name whole, so no @ and the engine's result is held to the saved one
    const { cell, at } = await open(await file(row3(c('E3', 'SUMPRODUCT(Col*1)', 5))));
    expect(cell('E3')).toMatchObject({ formula: '=SUMPRODUCT(Col*1)', value: 5, cachedOnly: true });
    expect(at('E3')).toBe(5);
  });

  it('the reviewer repro: ROUND(INDEX(Col,0),0) saved 5 stays 5 as a cached-only formula, reported, and a changed precedent does not turn it into #VALUE!', async () => {
    const { wb, id, dataId, loss, at, cell } = await open(await repro());
    expect(at('E3')).toBe(5);
    expect(cell('E3')).toMatchObject({ formula: '=ROUND(INDEX(Col,0),0)', value: 5, cachedOnly: true });
    expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')).toMatchObject({ count: 1, where: ['Sheet1'], state: 'kept' });
    wb.setCellValue(dataId, 2, 1, 99); // Data!B3 is a precedent of Col
    expect(wb.getCellCalculatedValue(id, 2, 4)).toBe(5);
    const out = await exportToXlsx(wb);
    const sheet = await read(out, 'xl/worksheets/sheet1.xml');
    expect(sheet).toMatch(/<c r="E3"[^>]*><f>ROUND\(INDEX\(Col,0\),0\)<\/f><v>5<\/v><\/c>/);
    expect(sheet).not.toContain('t="e"');
  });

  it('with recalculateOnLoad it is the same, and a formula that reads it is evaluated again from the saved value', async () => {
    const { at, cell, loss } = await open(await file(row3(c('E3', 'ROUND(INDEX(Col,0),0)', 5), c('F3', 'E3+1', 6))), true);
    expect(at('E3')).toBe(5);
    expect(cell('E3')?.cachedOnly).toBe(true);
    expect(at('F3')).toBe(6);
    expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')?.count).toBe(1);
  });

  it('it joins the legacy arrays that keep their saved cells in one report item', async () => {
    const bytes = await file(row3(c('E3', 'ROUND(INDEX(Col,0),0)', 5)) + `<row r="4"><c r="E4"><f t="array" ref="E4:E5">ROUND(Data!B2:B3,0)+100</f><v>1</v></c><c r="E5"><v>2</v></c></row>`);
    const { loss, cell } = await open(bytes);
    const item = loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly');
    expect(cell('E3')?.cachedOnly).toBe(true);
    expect(item?.count).toBe(2);
    expect(item?.where).toEqual(['Sheet1']);
  });

  it('SUM(Col) and COUNT(Col) match what the file saved: they stay calculated, with the saved value, and follow a precedent', async () => {
    for (const recalculateOnLoad of [false, true]) {
      const { wb, id, dataId, loss, at, cell } = await open(await file(row3(c('E3', 'SUM(Col)', 28), c('F3', 'COUNT(Col)', 5))), recalculateOnLoad);
      expect(cell('E3')?.cachedOnly).toBeUndefined();
      expect(cell('F3')?.cachedOnly).toBeUndefined();
      expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')).toBeUndefined();
      expect(at('E3')).toBe(28);
      wb.setCellValue(dataId, 2, 1, 99); // Data!B3: 5 -> 99
      expect(wb.getCellCalculatedValue(id, 2, 4)).toBe(122);
    }
  });

  it('a result equal to the saved one within the precision a file keeps stays calculated and shows exactly what the file saved', async () => {
    const { cell, at } = await open(await file(row3(c('E3', 'SUM(Col)', '28.0000000000001'))));
    expect(cell('E3')?.cachedOnly).toBeUndefined();
    expect(at('E3')).toBe(28.0000000000001);
  });

  it('a volatile formula is not frozen: its result differs from the saved one by nature', async () => {
    const { cell } = await open(await file(row3(c('E3', 'RAND()+COUNT(Col)*0+1000', 1))));
    expect(cell('E3')?.cachedOnly).toBeUndefined();
  });

  it('a formula the file saved no value for is calculated (there is nothing to keep)', async () => {
    const { at, cell } = await open(await file(row3(c('E3', 'ROUND(INDEX(Col,0),0)'))));
    expect(cell('E3')?.cachedOnly).toBeUndefined();
    expect(at('E3')).toBe('#VALUE!');
  });

  it('a name inside a name that is a call is looked at too, and a call that has the name of a name (`Col(`) is not', async () => {
    expect(usesMultiCellName('=ROUND(Col,0)', new Set(['COL']))).toBe(true);
    expect(usesMultiCellName('=ROUND(col,0)', new Set(['COL']))).toBe(true);
    expect(usesMultiCellName('=Col(1)', new Set(['COL']))).toBe(false);
    expect(usesMultiCellName('=ROUND(Other,0)', new Set(['COL']))).toBe(false);
    expect(usesMultiCellName('=ROUND(Col,0)', new Set())).toBe(false);
    expect(usesMultiCellName('=ROUND(Col,"', new Set(['COL']))).toBe(false);
    expect(usesMultiCellName('=Col', multiCellDefinedNames([{ name: 'Col', refersTo: 'Data!$B$2:$B$6' }]))).toBe(true);
  });

  it('past the budget of evaluations the rest are not compared: they stay calculated with the saved value, and the count is reported (a file chooses how many there are)', async () => {
    const rows = Array.from({ length: 2001 }, (_, i) => `<row r="${i + 3}">${c(`E${i + 3}`, 'SUM(Col)', 28)}</row>`).join('');
    const { wb, id, dataId, cell, at, loss } = await open(await file(rows));
    expect(cell('E3')?.cachedOnly).toBeUndefined();
    expect(cell('E2002')?.cachedOnly).toBeUndefined();
    expect(cell('E2003')?.cachedOnly).toBeUndefined();
    expect(at('E2003')).toBe(28);
    expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')).toBeUndefined();
    expect(loss.items.find((i) => i.label.includes('not compared'))).toMatchObject({ id: 'xlsx.package.sizeLimit', count: 1, state: 'approximated' });
    wb.setCellValue(dataId, 1, 1, 100); // Data!B2 is a precedent of Col: the formula past the budget is still live
    expect(wb.getCellCalculatedValue(id, 2002, 4)).toBe(126);
  });

  it('100,000 SUM(Col) formulas that saved 5 (the engine says 28): none past the budget is frozen, the count is reported', async () => {
    const rows = Array.from({ length: 100000 }, (_, i) => `<row r="${i + 3}">${c(`E${i + 3}`, 'SUM(Col)', 5)}</row>`).join('');
    const { cell, at, loss } = await open(await file(rows));
    expect(cell('E2002')).toMatchObject({ cachedOnly: true, value: 5 });
    expect(cell('E2003')?.cachedOnly).toBeUndefined();
    expect(at('E2003')).toBe(5);
    expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')?.count).toBe(2000);
    expect(loss.items.find((i) => i.label.includes('not compared'))?.count).toBe(98000);
  }, 60000);
});

describe('a name that is volatile for the engine but gives the same result every time is still held to the saved value', () => {
  /** A file with `Dyn` = `OFFSET(Data!$B$2,0,0,5,1)` and the cells given. */
  async function withName(name: string, refersTo: string, rows: string): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(await file(rows));
    const xml = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', xml.replace('</definedNames>', `<definedName name="${name}">${refersTo}</definedName></definedNames>`));
    return zip.generateAsync({ type: 'uint8array' });
  }

  it('Dyn = OFFSET(Data!$B$2,0,0,5,1), F3 = ROUND(Dyn,0) saved 5: kept on the first open, cached-only, reported', async () => {
    for (const recalculateOnLoad of [false, true]) {
      const { at, cell, loss } = await open(await withName('Dyn', 'OFFSET(Data!$B$2,0,0,5,1)', row3(c('F3', 'ROUND(INDEX(Dyn,0),0)', 5))), recalculateOnLoad);
      expect(at('F3')).toBe(5);
      expect(cell('F3')).toMatchObject({ formula: '=ROUND(INDEX(Dyn,0),0)', value: 5, cachedOnly: true });
      expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')?.count).toBe(1);
    }
  });

  it('SUM(Dyn) that saved what the engine gets stays calculated (and live)', async () => {
    const { wb, id, dataId, at, cell } = await open(await withName('Dyn', 'OFFSET(Data!$B$2,0,0,5,1)', row3(c('F3', 'SUM(Dyn)', 28))));
    expect(cell('F3')?.cachedOnly).toBeUndefined();
    expect(at('F3')).toBe(28);
    wb.setCellValue(dataId, 1, 1, 100);
    expect(wb.getCellCalculatedValue(id, 2, 5)).toBe(126);
  });

  it('a name with RAND (or one that refers to another that does) is not held to a saved value: it stays live', async () => {
    for (const formula of ['Rnd*0+Col', 'Rnd2*0+1']) {
      const zip = await JSZip.loadAsync(await withName('Rnd', 'RAND()', row3(c('F3', formula, 99))));
      const xml = await zip.file('xl/workbook.xml')!.async('string');
      zip.file('xl/workbook.xml', xml.replace('</definedNames>', '<definedName name="Rnd2">Rnd+1</definedName></definedNames>'));
      const { cell, loss } = await open(await zip.generateAsync({ type: 'uint8array' }));
      expect(cell('F3')?.cachedOnly).toBeUndefined();
      expect(loss.items.find((i) => i.id === 'xlsx.formulas.cachedOnly')).toBeUndefined();
    }
  });

  it('a formula that calls RAND itself and uses a multi-cell name is live too', async () => {
    const { cell } = await open(await file(row3(c('F3', 'ROUND(RAND()*0+Col,0)', 99))));
    expect(cell('F3')?.cachedOnly).toBeUndefined();
  });
});

describe('keepSavedFormula on a cell that is no calculated formula', () => {
  it('is false and changes nothing: a value, an empty cell', () => {
    const wb = new WorkbookImpl('w', 'W');
    const id = [...wb.sheets.keys()][0];
    wb.setCellValue(id, 0, 0, 7);
    expect(wb.keepSavedFormula(id, 0, 0, '=A2', 5, () => false, false)).toBe(false);
    expect(wb.keepSavedFormula(id, 4, 4, '=A2', 5, () => false, false)).toBe(false);
    expect(wb.getCellCalculatedValue(id, 0, 0)).toBe(7);
  });
});
