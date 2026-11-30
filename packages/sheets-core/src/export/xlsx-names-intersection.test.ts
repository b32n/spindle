import JSZip from 'jszip';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { definedNameSupport, multiCellDefinedNames, withImplicitIntersection, withoutImplicitIntersection } from './xlsx-formulas';
import { WorkbookImpl } from '../workbook';

const read = async (bytes: Uint8Array, name: string): Promise<string> => (await JSZip.loadAsync(bytes)).file(name)!.async('string');

/** A file with `Data!B2:B6` = 2, 5, 5, 7, 9 (and A1:E1 = 1..5 on Data), the given names, and the given cells (`rows`: the XML of rows 3 and later) on Sheet1. */
async function file(defs: string, rows: string): Promise<Uint8Array> {
  const wb = new WorkbookImpl('w', 'W');
  const data = wb.addSheet('Data').id;
  [2, 5, 5, 7, 9].forEach((v, i) => wb.setCellValue(data, 1 + i, 1, v));
  [1, 2, 3, 4, 5].forEach((v, i) => wb.setCellValue(data, 0, i, v));
  const zip = await JSZip.loadAsync(await exportToXlsx(wb));
  const xml = await zip.file('xl/workbook.xml')!.async('string');
  zip.file('xl/workbook.xml', xml.replace('</sheets>', `</sheets><definedNames>${defs}</definedNames>`));
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  zip.file('xl/worksheets/sheet1.xml', sheet.includes('<sheetData/>') ? sheet.replace('<sheetData/>', `<sheetData>${rows}</sheetData>`) : sheet.replace('</sheetData>', `${rows}</sheetData>`));
  return zip.generateAsync({ type: 'uint8array' });
}

const open = async (bytes: Uint8Array): Promise<{ wb: WorkbookImpl; id: string; at: (ref: string) => unknown; cell: (ref: string) => ReturnType<WorkbookImpl['getCell']> }> => {
  const wb = new WorkbookImpl('b', 'B');
  // (calculated again: the saved values are the Excel ones, and a spill or a wrong value would show only after a recalculation)
  await importFromXlsx(bytes, wb, { recalculateOnLoad: true });
  const id = [...wb.sheets.keys()][0];
  const pos = (ref: string): [number, number] => [Number(ref.slice(1)) - 1, ref.charCodeAt(0) - 65];
  return {
    wb,
    id,
    at: (ref) => wb.getCellCalculatedValue(id, ...pos(ref)),
    cell: (ref) => wb.getCell(id, ...pos(ref)),
  };
};

const dn = (name: string, ref: string) => `<definedName name="${name}">${ref}</definedName>`;
/** A cell whose saved result is `#VALUE!` (no cell of the name in its row or column): what Excel saves, so the import keeps the calculated formula. */
const err = (ref: string, f: string) => `<c r="${ref}" t="e"><f>${f}</f><v>#VALUE!</v></c>`;
const c = (ref: string, f: string, v: number, attrs = '') => `<c r="${ref}"><f${attrs}>${f}</f><v>${v}</v></c>`;

describe('a legacy formula that uses a name that can be more than one cell intersects it, as for a literal range', () => {
  it('the reviewer repro: Col = Data!$B$2:$B$6 and E3 = Col*2 shows 10 (the cell of the name in row 3), and E4 and E5 stay empty', async () => {
    const { at, cell } = await open(await file(dn('Col', 'Data!$B$2:$B$6'), `<row r="3">${c('E3', 'Col*2', 10)}</row>`));
    expect(at('E3')).toBe(10);
    expect(cell('E3')).toMatchObject({ formula: '=@Col*2' });
    expect(cell('E3')?.cachedOnly).toBeUndefined();
    expect(cell('E4')).toBeUndefined();
    expect(cell('E5')).toBeUndefined();
    expect(at('E4')).toBeFalsy();
  });

  it('a whole column, a name that uses such a name, a row vector (by column), a 3D reference and a call that can return a range', async () => {
    const bytes = await file(
      [
        dn('Whole', 'Data!$B:$B'),
        dn('Alias', 'Col'),
        dn('Col', 'Data!$B$2:$B$6'),
        dn('Wide', 'Data!$A$1:$E$1'),
        dn('Span', 'Sheet1:Data!$B$3'),
        dn('Calc', 'OFFSET(Data!$B$2,0,0,5,1)'),
        dn('Out', 'Data!$B$9:$B$10'),
      ].join(''),
      `<row r="3">${c('A3', 'Whole*2', 10)}${c('B3', 'Alias*2', 10)}${c('C3', 'Calc*2', 10)}</row>` +
        `<row r="4">${c('A4', 'Whole*2', 10)}${err('B4', 'Out+1')}${c('C4', 'Wide+0', 3)}${c('D4', 'Wide+0', 4)}${err('F4', 'Wide+0')}</row>` +
        `<row r="5">${c('A5', 'Span+1', 6)}</row>`
    );
    const { at, cell } = await open(bytes);
    expect(at('A3')).toBe(10); // row 3 of B:B
    expect(at('B3')).toBe(10);
    expect(at('C3')).toBe(10); // OFFSET: row 3 of the block
    expect(at('A4')).toBe(10); // row 4 of B:B is 5
    expect(at('B4')).toBe('#VALUE!'); // no cell of B9:B10 in row 4
    expect(at('C4')).toBe(3); // column C of A1:E1
    expect(at('D4')).toBe(4);
    expect(at('F4')).toBe('#VALUE!'); // no cell of A1:E1 in column F
    expect(cell('A3')?.formula).toBe('=@Whole*2');
    expect(cell('B3')?.formula).toBe('=@Alias*2');
    expect(cell('C3')?.formula).toBe('=@Calc*2');
    // nothing spilled
    for (const ref of ['A6', 'B5', 'B6', 'C5', 'C6', 'D5', 'D6', 'E4']) expect([ref, cell(ref)]).toEqual([ref, undefined]);
    expect(at('A5')).toBeDefined();
  });

  it('a name that is one cell or a constant is left as it is; a name inside a call is not touched (SUM takes the whole range)', async () => {
    const bytes = await file(
      [dn('One', 'Data!$B$2'), dn('Rate', '0.5'), dn('Both', 'One*Rate'), dn('Col', 'Data!$B$2:$B$6')].join(''),
      `<row r="3">${c('A3', 'One*2', 4)}${c('B3', 'Rate+Both', 2)}${c('C3', 'SUM(Col)', 28)}${c('D3', 'SUM(Col)*2', 56)}${c('E3', 'IF(1,Col,0)', 5)}</row>`
    );
    const { at, cell } = await open(bytes);
    expect(cell('A3')?.formula).toBe('=One*2');
    expect(cell('B3')?.formula).toBe('=Rate+Both');
    expect(cell('C3')?.formula).toBe('=SUM(Col)');
    expect(cell('D3')?.formula).toBe('=SUM(Col)*2');
    expect([at('A3'), at('B3'), at('C3'), at('D3')]).toEqual([4, 1.5, 28, 56]);
  });

  it('array and dynamic-array formulas still spill, and so does a formula typed in the editor', async () => {
    const bytes = await file(
      dn('Col', 'Data!$B$2:$B$6'),
      `<row r="3">${c('G3', 'Col*2', 4, ' t="array" ref="G3:G7"')}</row>`
    );
    const { wb, id, at, cell } = await open(bytes);
    expect(cell('G3')?.formula).toBe('=Col*2'); // no @: the array mark says it is an array
    expect([at('G3'), at('G4'), at('G5'), at('G6'), at('G7')]).toEqual([4, 10, 10, 14, 18]);
    wb.setFormula(id, 0, 8, '=Col*2');
    expect([wb.getCellCalculatedValue(id, 0, 8), wb.getCellCalculatedValue(id, 1, 8), wb.getCellCalculatedValue(id, 4, 8)]).toEqual([4, 10, 18]);
    wb.setFormula(id, 0, 9, '=@Col*2');
    expect(wb.getCellCalculatedValue(id, 0, 9)).toBe('#VALUE!'); // row 1 is not in B2:B6
  });

  it('exports the text the file had (no @), and the same file comes back with the same parts', async () => {
    const bytes = await file(dn('Col', 'Data!$B$2:$B$6') + dn('One', 'Data!$B$2'), `<row r="3">${c('E3', 'Col*2', 10)}${c('F3', 'One*2', 4)}</row>`);
    const { wb } = await open(bytes);
    const out = await exportToXlsx(wb);
    const sheet = await read(out, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<f>Col*2</f>');
    expect(sheet).toContain('<f>One*2</f>');
    expect(sheet).not.toContain('@');
    expect(sheet).not.toContain('SINGLE');
    const again = await open(out);
    expect(again.cell('E3')?.formula).toBe('=@Col*2');
    expect(again.at('E3')).toBe(10);
    // (the parts, not the ZIP bytes: the writer stamps each entry with the time of the export)
    const second = await exportToXlsx(again.wb);
    for (const part of ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) expect(await read(second, part)).toBe(await read(out, part));
  });

  it('a formula typed as =@Col*2 in the editor goes out as the legacy intersection; one with a single-cell name keeps its @ as a function', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const data = wb.addSheet('Data').id;
    wb.setCellValue(data, 2, 1, 6);
    wb.addDefinedName({ name: 'Col', refersTo: 'Data!$B$2:$B$6' });
    wb.addDefinedName({ name: 'One', refersTo: 'Data!$B$3' });
    wb.setFormula(wb.activeSheetId, 2, 4, '=@Col*2');
    wb.setFormula(wb.activeSheetId, 2, 5, '=@One*2');
    const sheet = await read(await exportToXlsx(wb), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<f>Col*2</f>');
    expect(sheet).toMatch(/_xlfn\.SINGLE\(One\)\*2/);
  });
});

describe('multiCellDefinedNames and the intersection text functions', () => {
  const defs = (o: Record<string, string>) => Object.entries(o).map(([name, refersTo]) => ({ name, refersTo }));

  it('classifies definitions: ranges, columns, rows, 3D, arrays, calls, unions and names that use them can be more than one cell', () => {
    const multi = multiCellDefinedNames(
      defs({
        r: 'Data!$A$1:$B$2',
        col: 'Data!$A:$A',
        row: 'Data!$1:$2',
        d3: 'Sheet1:Data!$A$1',
        arr: '{1,2,3}',
        call: 'OFFSET(Data!$A$1,0,0,2,1)',
        agg: 'SUM(Data!$A$1:$A$3)*2',
        aggUser: 'Col2+1',
        col2: 'sum(r)+MAX(Data!$A:$A)',
        union: 'Data!$A$1,Data!$B$2',
        inter: 'Data!$A$1:$B$2 Data!$B$1:$C$2',
        user: 'R*2',
        s: 'Data!$C$1:$C$2',
        two: 'R+S', // (uses two ranges: the second one finds it a range already)
        chain: 'USER+1',
        self: 'SELF+1',
        one: 'Data!$A$1',
        num: '0.5',
        text: '"x"',
        err: '#N/A',
        arith: 'One*2+Num%',
        sign: '-ONE',
        at: '@One',
        unreadable: 'Table1[Col]',
        missing: 'Nothing+1',
      })
    );
    expect([...multi].sort()).toEqual(['ARR', 'CALL', 'CHAIN', 'COL', 'D3', 'INTER', 'R', 'ROW', 'S', 'TWO', 'UNION', 'USER']);
  });

  it('puts @ before a multi-cell name operand and takes it off again, the way it does for a range', () => {
    const multi = new Set(['COL']);
    expect(withImplicitIntersection('Col*2', multi)).toBe('@Col*2');
    expect(withImplicitIntersection('Sheet1!Col*2', multi)).toBe('@Sheet1!Col*2');
    expect(withImplicitIntersection("1+'My Sheet'!col", multi)).toBe("1+@'My Sheet'!col");
    expect(withImplicitIntersection('Col*Col', multi)).toBe('@Col*@Col');
    expect(withImplicitIntersection('Col(1)*2', multi)).toBe('Col(1)*2'); // a call
    expect(withImplicitIntersection('SUM(Col)', multi)).toBe('SUM(Col)');
    expect(withImplicitIntersection('Other*2', multi)).toBe('Other*2');
    expect(withImplicitIntersection('Col*2', new Set())).toBe('Col*2');
    expect(withImplicitIntersection('Col*2')).toBe('Col*2');
    expect(withImplicitIntersection('Col+A1:A3', multi)).toBe('@Col+@A1:A3');
    expect(withImplicitIntersection('Total:Total', new Set(['TOTAL']))).toBe('Total:Total'); // a range of names: left alone
    expect(withImplicitIntersection('@Col*2', multi)).toBe('@Col*2'); // already explicit
    expect(withImplicitIntersection('Col Col', multi)).toBe('Col Col'); // an intersection
    expect(withoutImplicitIntersection('@Col*2', multi)).toBe('Col*2');
    expect(withoutImplicitIntersection('@Sheet1!Col*2+@A1:A3', multi)).toBe('Sheet1!Col*2+A1:A3');
    expect(withoutImplicitIntersection('@Other*2', multi)).toBe('@Other*2');
    expect(withoutImplicitIntersection('@Col*2')).toBe('@Col*2');
    expect(withoutImplicitIntersection('SUM(@Col)', multi)).toBe('SUM(@Col)');
  });
});

describe('definedNameSupport', () => {
  it('says what the editor does with a definition: calculates it, calculates it with these names, keeps it as text, or keeps it as text for a relative reference', () => {
    expect(definedNameSupport('Sheet1!$A$1:$B$2')).toBe(true);
    expect(definedNameSupport('0.5')).toBe(true);
    expect([...(definedNameSupport('Sheet1!$A$1*Rate+Tax') as string[])].sort()).toEqual(['RATE', 'TAX']);
    expect(definedNameSupport('Sheet1!$1:$2,Sheet1!$A:$A')).toBe(true); // print titles
    expect(definedNameSupport('Sheet1!A1')).toBe('relative');
    expect(definedNameSupport('Sheet1!$A$1,Sheet1!B2')).toBe('relative');
    expect(definedNameSupport('Sheet1!A1:B2', true)).toBe(true); // a print area is read as absolute
    expect(definedNameSupport('SUM(')).toBe(false);
    expect(definedNameSupport('Table1[Col]')).toBe(false);
    expect(definedNameSupport('NoSuchFunction(1)')).toBe(false);
    expect(definedNameSupport(Array.from({ length: 70 }, (_, i) => `n_${i}`).join('+'))).toBe(false); // too many names
  });
});
