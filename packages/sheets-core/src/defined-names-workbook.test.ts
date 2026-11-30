import { WorkbookImpl } from './workbook';
import { DefinedNameError } from './defined-names';
import type { WorkbookData } from './types';

function book(): { wb: WorkbookImpl; s1: string; s2: string; s3: string } {
  const wb = new WorkbookImpl('b', 'B');
  const s1 = wb.activeSheetId;
  const s2 = wb.addSheet('Data').id;
  const s3 = wb.addSheet('Extra').id;
  return { wb, s1, s2, s3 };
}
const val = (wb: WorkbookImpl, sheet: string, r: number, c: number) => wb.getCellCalculatedValue(sheet, r, c);
const names = (wb: WorkbookImpl) => wb.getDefinedNames().map((n) => `${n.scope ?? '*'}|${n.name}|${n.refersTo}`);

describe('defined names: scope', () => {
  it('a sheet-scoped name wins over the workbook name on its sheet, and a workbook name is seen everywhere', () => {
    const { wb, s1, s2 } = book();
    wb.setCellValue(s1, 0, 0, 1);
    wb.setCellValue(s2, 0, 0, 2);
    wb.addDefinedName({ name: 'X', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'x', refersTo: 'Data!$A$1', scope: s2 });
    wb.setFormula(s1, 5, 0, '=X');
    wb.setFormula(s2, 5, 0, '=X');
    expect(val(wb, s1, 5, 0)).toBe(1);
    expect(val(wb, s2, 5, 0)).toBe(2);
    // the sheet-qualified form reaches the local name from another sheet, and the workbook name from anywhere
    wb.setFormula(s1, 6, 0, '=Data!X');
    wb.setFormula(s2, 6, 0, '=Sheet1!X');
    expect(val(wb, s1, 6, 0)).toBe(2);
    expect(val(wb, s2, 6, 0)).toBe(1);
    expect(wb.getDefinedName('X', s2)?.refersTo).toBe('Data!$A$1');
    expect(wb.resolveDefinedName('x', s2)?.scope).toBe(s2);
    expect(wb.resolveDefinedName('x', s1)?.scope).toBeUndefined();
    expect(wb.resolveDefinedName('x')?.scope).toBeUndefined(); // the active sheet is Sheet1
    // deleting the local name hands the sheet back to the workbook's
    wb.deleteDefinedName('X', s2);
    expect(val(wb, s2, 5, 0)).toBe(1);
  });

  it('names are unique per scope in any case, and the same name may be local to two sheets', () => {
    const { wb, s1, s2 } = book();
    wb.addDefinedName({ name: 'Rate', refersTo: '1', scope: s1 });
    wb.addDefinedName({ name: 'RATE', refersTo: '2', scope: s2 });
    wb.addDefinedName({ name: 'rate', refersTo: '3' });
    expect(() => wb.addDefinedName({ name: 'rAtE', refersTo: '4', scope: s1 })).toThrow(/already exists on this sheet/);
    expect(() => wb.addDefinedName({ name: 'rAtE', refersTo: '4' })).toThrow(/already exists\./);
    expect(() => wb.addDefinedName({ name: 'Z', refersTo: '1', scope: 'nope' })).toThrow(/does not exist/);
    expect(wb.getDefinedNames().map((n) => n.name)).toEqual(['rate', 'Rate', 'RATE']);
  });
});

describe('defined names: forms of definition', () => {
  it('constants, arrays, text, names that use names, 3D references, whole columns and formulas with functions', () => {
    const { wb, s1, s2, s3 } = book();
    wb.setCellValue(s1, 0, 0, 1);
    wb.setCellValue(s2, 0, 0, 2);
    wb.setCellValue(s3, 0, 0, 4);
    wb.setCellValue(s1, 1, 0, 10);
    wb.addDefinedName({ name: 'Pi_2', refersTo: '=6.28' });
    wb.addDefinedName({ name: 'Greeting', refersTo: '"Hello"' });
    wb.addDefinedName({ name: 'Arr', refersTo: '{1,2,3}' });
    wb.addDefinedName({ name: 'Span', refersTo: 'Sheet1:Extra!$A$1' });
    wb.addDefinedName({ name: 'Col', refersTo: 'Sheet1!$A:$A' });
    wb.addDefinedName({ name: 'Net', refersTo: 'SUM(Col)' });
    wb.addDefinedName({ name: 'Gross', refersTo: 'Net*(1+Pi_2)' });
    wb.addDefinedName({ name: 'Lazy', refersTo: 'IF(Net>5,"big","small")' });
    wb.setFormula(s1, 3, 3, '=Greeting&" there"');
    wb.setFormula(s1, 4, 3, '=SUM(Arr)');
    wb.setFormula(s1, 5, 3, '=SUM(Span)');
    wb.setFormula(s1, 6, 3, '=Net');
    wb.setFormula(s1, 7, 3, '=Gross');
    wb.setFormula(s1, 8, 3, '=Lazy');
    wb.setFormula(s1, 9, 3, '=ROWS(Col)>0');
    expect(val(wb, s1, 3, 3)).toBe('Hello there');
    expect(val(wb, s1, 4, 3)).toBe(6);
    expect(val(wb, s1, 5, 3)).toBe(7);
    expect(val(wb, s1, 6, 3)).toBe(11);
    expect(val(wb, s1, 7, 3)).toBeCloseTo(11 * 7.28);
    expect(val(wb, s1, 8, 3)).toBe('big');
    expect(val(wb, s1, 9, 3)).toBe(true);
    // a change to the cells under a name reaches every formula that uses it, through the chain of names
    wb.setCellValue(s1, 1, 0, 0);
    expect(val(wb, s1, 6, 3)).toBe(1);
    expect(val(wb, s1, 7, 3)).toBeCloseTo(7.28);
    expect(val(wb, s1, 8, 3)).toBe('small');
    // the 3D name follows the sheet order
    wb.setCellValue(s2, 0, 0, 20);
    expect(val(wb, s1, 5, 3)).toBe(25);
  });

  it('a formula using a name is not a formula that must be recalculated every pass, unless the name holds a volatile function or a 3D reference', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'Plain', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Moving', refersTo: 'OFFSET(Sheet1!$A$1,1,0)' });
    wb.addDefinedName({ name: 'Wrapped', refersTo: 'Moving+1' });
    wb.setFormula(s1, 0, 2, '=Plain');
    wb.setFormula(s1, 1, 2, '=Wrapped');
    const graph = wb.getFormulaGraph();
    const volatileOf = (row: number) => [...graph.nodes.values()].find((n) => n.formula === (row === 0 ? '=Plain' : '=Wrapped'))?.volatile;
    expect(volatileOf(0)).toBe(false);
    expect(volatileOf(1)).toBe(true);
  });

  it('refuses a definition the editor cannot read, an empty one and an over-long one, and changes nothing', () => {
    const { wb } = book();
    for (const refersTo of ['', '   ', '=', '1+', 'SUM(', 'Table1[Col]', '[1]Sheet1!A1', 'x'.repeat(9000)]) {
      expect(() => wb.addDefinedName({ name: 'Bad', refersTo })).toThrow(DefinedNameError);
    }
    expect(wb.getDefinedNames()).toEqual([]);
    expect(wb.canUndo()).toBe(false);
  });

  it('a name that is a cycle, or that doubles at every step, or that is nested too deep, is #NAME? and never hangs', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'A_', refersTo: 'B_+1' });
    wb.addDefinedName({ name: 'B_', refersTo: 'A_+1' });
    wb.addDefinedName({ name: 'Self', refersTo: 'Self+1' });
    wb.setFormula(s1, 0, 0, '=A_');
    wb.setFormula(s1, 1, 0, '=Self');
    expect(String(val(wb, s1, 0, 0))).toMatch(/^#NAME/);
    expect(String(val(wb, s1, 1, 0))).toMatch(/^#NAME/);
    // n0 = 1, n1 = n0+n0, n2 = n1+n1 ... the expansion would be 2^40 leaves
    wb.addDefinedName({ name: 'n_0', refersTo: '1' });
    for (let i = 1; i <= 40; i++) wb.addDefinedName({ name: `n_${i}`, refersTo: `n_${i - 1}+n_${i - 1}` });
    wb.setFormula(s1, 2, 0, '=n_40');
    expect(String(val(wb, s1, 2, 0))).toMatch(/^#NAME/);
    wb.setFormula(s1, 3, 0, '=n_5');
    expect(val(wb, s1, 3, 0)).toBe(32);
    // a chain deeper than the limit
    wb.addDefinedName({ name: 'd_0', refersTo: '1' });
    for (let i = 1; i <= 50; i++) wb.addDefinedName({ name: `d_${i}`, refersTo: `d_${i - 1}+1` });
    wb.setFormula(s1, 4, 0, '=d_50');
    expect(String(val(wb, s1, 4, 0))).toMatch(/^#NAME/);
    wb.setFormula(s1, 5, 0, '=d_10');
    expect(val(wb, s1, 5, 0)).toBe(11);
  });

  it('a name the engine cannot read (kept as text) is #NAME? in a formula, is listed as not evaluable and keeps its text', () => {
    const { wb } = book();
    wb.setData({ ...wb.getData(), names: [{ name: 'Odd', refersTo: 'SUM(Table1[Col])' }, { name: 'Ghost', refersTo: 'NOSUCHFN(1)' }] });
    expect(wb.getDefinedNames()).toEqual([
      { name: 'Ghost', refersTo: 'NOSUCHFN(1)', evaluable: false },
      { name: 'Odd', refersTo: 'SUM(Table1[Col])', evaluable: false },
    ]);
    const s1 = wb.activeSheetId;
    wb.setFormula(s1, 0, 0, '=Odd+1');
    wb.setFormula(s1, 1, 0, '=Ghost');
    expect(String(val(wb, s1, 0, 0))).toMatch(/^#NAME/);
    expect(String(val(wb, s1, 1, 0))).toMatch(/^#NAME/);
    // it can still be commented and deleted
    expect(wb.updateDefinedName('Odd', undefined, { comment: 'text only' }).comment).toBe('text only');
    wb.deleteDefinedName('Odd');
    expect(wb.getDefinedName('Odd')).toBeUndefined();
  });
});

describe('defined names follow the sheets', () => {
  it('a sheet rename rewrites the names that refer to it, the text of names, and Sheet!Name in formulas', () => {
    const { wb, s1, s2 } = book();
    wb.setCellValue(s2, 0, 0, 7);
    wb.addDefinedName({ name: 'Seven', refersTo: 'Data!$A$1' });
    wb.addDefinedName({ name: 'Local', refersTo: "Data!$A$1*2", scope: s2 });
    wb.addDefinedName({ name: 'Span', refersTo: 'Data:Extra!$A$1' });
    wb.setFormula(s1, 0, 0, '=Seven+Data!Local');
    expect(val(wb, s1, 0, 0)).toBe(21);
    wb.renameSheet(s2, 'My Data');
    expect(names(wb)).toEqual([`*|Seven|'My Data'!$A$1`, `*|Span|'My Data':Extra!$A$1`.replace("'My Data':Extra", "'My Data:Extra'"), `${s2}|Local|'My Data'!$A$1*2`]);
    expect(wb.getCell(s1, 0, 0)?.formula).toBe("=Seven+'My Data'!Local");
    expect(val(wb, s1, 0, 0)).toBe(21);
    // and back, through undo
    wb.undo();
    expect(wb.getSheet(s2).name).toBe('Data');
    expect(wb.getDefinedName('Seven')?.refersTo).toBe('Data!$A$1');
  });

  it('two sheets that swap a numbered name keep their names pointing at the same sheets (the sheet-names design of S7)', () => {
    const wb = new WorkbookImpl('b', 'B');
    const a = wb.activeSheetId;
    const b = wb.addSheet('Second').id;
    // a document where two sheets were typed alike (two peers did it at once): the later one is shown as 'Dup (2)'
    wb.setData({ ...wb.getData(), sheets: wb.getData().sheets.map((sheet) => ({ ...sheet, name: 'Dup' })) });
    expect(wb.getSheet(b).name).toBe('Dup (2)');
    wb.setCellValue(b, 0, 0, 5);
    wb.addDefinedName({ name: 'Five', refersTo: "'Dup (2)'!$A$1" });
    wb.renameSheet(a, 'Other');
    // the second sheet now holds the plain name: the name followed it
    expect(wb.getSheet(b).name).toBe('Dup');
    expect(wb.getDefinedName('Five')?.refersTo).toBe('Dup!$A$1');
    wb.setFormula(a, 3, 3, '=Five');
    expect(val(wb, a, 3, 3)).toBe(5);
  });

  it('deleting a sheet takes its local names, turns the names that referred to it into #REF!, and shrinks a 3D name', () => {
    const { wb, s1, s2, s3 } = book();
    wb.setCellValue(s1, 0, 0, 1);
    wb.setCellValue(s2, 0, 0, 2);
    wb.setCellValue(s3, 0, 0, 4);
    wb.addDefinedName({ name: 'OnData', refersTo: 'Data!$A$1' });
    wb.addDefinedName({ name: 'Mixed', refersTo: 'Sheet1!$A$1+Data!$A$1' });
    wb.addDefinedName({ name: 'Local', refersTo: 'Sheet1!$A$1', scope: s2 });
    wb.addDefinedName({ name: 'Span', refersTo: 'Sheet1:Data!$A$1' });
    wb.addDefinedName({ name: 'Print', refersTo: 'Data!$A$1' });
    wb.setPrintArea(s2, 'Data!$A$1:$B$2');
    wb.setFormula(s1, 5, 0, '=OnData');
    wb.setFormula(s1, 6, 0, '=Mixed');
    wb.setFormula(s1, 7, 0, '=SUM(Span)');
    expect(val(wb, s1, 7, 0)).toBe(3);
    wb.deleteSheet(s2);
    expect(wb.getDefinedNames().map((n) => `${n.name}=${n.refersTo}`)).toEqual(['Mixed=Sheet1!$A$1+#REF!', 'OnData=#REF!', 'Print=#REF!', 'Span=Sheet1:Sheet1!$A$1']);
    expect(wb.getPrintArea(s2 as never)).toBeUndefined();
    expect(String(val(wb, s1, 5, 0))).toBe('#REF!');
    expect(String(val(wb, s1, 6, 0))).toBe('#VALUE!'); // #REF! as an operand, like a typed =#REF!+1
    expect(val(wb, s1, 7, 0)).toBe(1);
    // a sheet added later with the same name does not revive them
    wb.addSheet('Data');
    expect(wb.getDefinedName('OnData')?.refersTo).toBe('#REF!');
  });

  it('inserting and deleting rows moves the references of a name and its text; deleting every row of it makes it #REF!', () => {
    const { wb, s1 } = book();
    for (let r = 0; r < 6; r++) wb.setCellValue(s1, r, 0, r + 1);
    wb.addDefinedName({ name: 'Mid', refersTo: 'Sheet1!$A$2:$A$4' });
    wb.addDefinedName({ name: 'One', refersTo: 'Sheet1!$A$3' });
    wb.setFormula(s1, 0, 2, '=SUM(Mid)');
    wb.setFormula(s1, 1, 2, '=One');
    expect([val(wb, s1, 0, 2), val(wb, s1, 1, 2)]).toEqual([9, 3]);
    wb.getSheet(s1).insertRows(0, 2);
    expect(names(wb)).toEqual(['*|Mid|Sheet1!$A$4:$A$6', '*|One|Sheet1!$A$5']);
    // (the formulas moved down with the rows)
    expect(val(wb, s1, 2, 2)).toBe(9);
    wb.getSheet(s1).deleteRows(3, 1); // the first row of Mid: the range keeps what survives
    expect(names(wb)).toEqual(['*|Mid|Sheet1!$A$4:$A$5', '*|One|Sheet1!$A$4']);
    wb.getSheet(s1).deleteRows(3, 1); // the row of One, and now the first of Mid
    expect(names(wb)).toEqual(['*|Mid|Sheet1!$A$4:$A$4', '*|One|#REF!']);
    expect(val(wb, s1, 2, 2)).toBe(4); // =SUM(Mid) reads what is left of Mid ( =One was in a deleted row)
    wb.getSheet(s1).deleteRows(3, 1);
    expect(wb.getDefinedName('Mid')?.refersTo).toBe('#REF!');
  });

  it('inserting columns and rows through undo and redo restores names exactly', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'Cell', refersTo: 'Sheet1!$B$2' });
    wb.recordHistory();
    wb.getSheet(s1).insertCols(0, 1);
    expect(wb.getDefinedName('Cell')?.refersTo).toBe('Sheet1!$C$2');
    wb.undo();
    expect(wb.getDefinedName('Cell')?.refersTo).toBe('Sheet1!$B$2');
    wb.redo();
    expect(wb.getDefinedName('Cell')?.refersTo).toBe('Sheet1!$C$2');
  });
});

describe('defined names: editing', () => {
  it('renaming a name rewrites the formulas and names that use it, changing case only keeps them, and undo restores', () => {
    const { wb, s1, s2 } = book();
    wb.setCellValue(s1, 0, 0, 5);
    wb.addDefinedName({ name: 'Base', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Doubled', refersTo: 'Base*2' });
    wb.addDefinedName({ name: 'Base', refersTo: 'Data!$A$1', scope: s2 }); // another name that is called Base, on Data
    wb.setCellValue(s2, 0, 0, 100);
    wb.setFormula(s1, 2, 0, '=Doubled+Base');
    wb.setFormula(s2, 2, 0, '=Base');
    expect(val(wb, s1, 2, 0)).toBe(15);
    wb.updateDefinedName('Base', undefined, { name: 'Basis' });
    expect(wb.getCell(s1, 2, 0)?.formula).toBe('=Doubled+Basis');
    expect(wb.getDefinedName('Doubled')?.refersTo).toBe('Basis*2');
    expect(wb.getCell(s2, 2, 0)?.formula).toBe('=Base'); // the local name on Data was not the one renamed
    expect(val(wb, s1, 2, 0)).toBe(15);
    expect(val(wb, s2, 2, 0)).toBe(100);
    wb.updateDefinedName('Basis', undefined, { name: 'BASIS' });
    expect(wb.getDefinedName('basis')?.name).toBe('BASIS');
    wb.undo();
    wb.undo();
    expect(wb.getDefinedName('Base')?.name).toBe('Base');
    expect(wb.getCell(s1, 2, 0)?.formula).toBe('=Doubled+Base');
    expect(val(wb, s1, 2, 0)).toBe(15);
  });

  it('refuses a rename to a name in use or an invalid one, a change of a missing name, and renaming a built-in; edits the definition and comment', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'One', refersTo: '1' });
    wb.addDefinedName({ name: 'Two', refersTo: '2' });
    wb.setPrintArea(s1, 'Sheet1!$A$1:$B$2');
    expect(() => wb.updateDefinedName('One', undefined, { name: 'two' })).toThrow(/already exists/);
    expect(() => wb.updateDefinedName('One', undefined, { name: 'A1' })).toThrow(DefinedNameError);
    expect(() => wb.updateDefinedName('Nope', undefined, { name: 'X' })).toThrow(/no name/);
    expect(() => wb.updateDefinedName('_xlnm.Print_Area', s1, { name: 'X' })).toThrow(/built-in/);
    expect(() => wb.updateDefinedName('One', undefined, { refersTo: '1+' })).toThrow(DefinedNameError);
    expect(wb.updateDefinedName('One', undefined, { refersTo: '11', comment: 'eleven', hidden: true })).toMatchObject({ refersTo: '11', comment: 'eleven', hidden: true });
    expect(wb.updateDefinedName('One', undefined, { comment: undefined }).comment).toBeUndefined();
    expect(wb.updateDefinedName('_xlnm.Print_Area', s1, { refersTo: 'Sheet1!$A$1:$C$3' }).refersTo).toBe('Sheet1!$A$1:$C$3');
    expect(() => wb.deleteDefinedName('Nope')).toThrow(/no name/);
  });

  it('print area and titles are stored per sheet, validated, cleared with undefined, and undoable', () => {
    const { wb, s1, s2 } = book();
    wb.setPrintArea(s1, 'Sheet1!$A$1:$D$20');
    wb.setPrintTitles(s2, 'Data!$1:$2,Data!$A:$A');
    expect(wb.getPrintArea(s1)).toBe('Sheet1!$A$1:$D$20');
    expect(wb.getPrintTitles(s2)).toBe('Data!$1:$2,Data!$A:$A');
    expect(wb.getPrintArea(s2)).toBeUndefined();
    expect(() => wb.setPrintArea(s1, 'not a reference+')).toThrow(DefinedNameError);
    expect(() => wb.setPrintArea('nope', 'Sheet1!$A$1')).toThrow(DefinedNameError);
    wb.setPrintArea(s2, undefined); // nothing to clear
    wb.setPrintArea(s1, undefined);
    expect(wb.getPrintArea(s1)).toBeUndefined();
    wb.undo();
    expect(wb.getPrintArea(s1)).toBe('Sheet1!$A$1:$D$20');
    // names that are print settings are not reachable by a formula as names a person typed
    expect(() => wb.addDefinedName({ name: '_xlnm.Print_Area', refersTo: 'Sheet1!$A$1', scope: s1 })).toThrow(DefinedNameError);
  });

  it('getNameForRange finds the name of exactly the selected block, not hidden or shadowed ones', () => {
    const { wb, s1, s2 } = book();
    wb.addDefinedName({ name: 'Zeta', refersTo: 'Sheet1!$B$2:$C$3' });
    wb.addDefinedName({ name: 'Alpha', refersTo: 'Sheet1!$C$3:$B$2' });
    wb.addDefinedName({ name: 'Cell', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Quiet', refersTo: 'Sheet1!$E$5', hidden: true });
    wb.addDefinedName({ name: 'Col', refersTo: 'Sheet1!$A:$A' });
    wb.addDefinedName({ name: 'Calc', refersTo: 'Sheet1!$A$1+1' });
    wb.addDefinedName({ name: 'Other', refersTo: 'Data!$A$1' });
    wb.addDefinedName({ name: 'Cell', refersTo: 'Sheet1!$F$6', scope: s1 }); // shadows the workbook's Cell on Sheet1
    wb.setPrintArea(s1, 'Sheet1!$H$8');
    const block = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ startRow: r1, startCol: c1, endRow: r2, endCol: c2 });
    expect(wb.getNameForRange(block(1, 1, 2, 2))).toBe('Alpha');
    expect(wb.getNameForRange(block(2, 2, 1, 1), s1)).toBe('Alpha');
    expect(wb.getNameForRange(block(0, 0))).toBeUndefined(); // shadowed
    expect(wb.getNameForRange(block(5, 5))).toBe('Cell');
    expect(wb.getNameForRange(block(4, 4))).toBeUndefined(); // hidden
    expect(wb.getNameForRange(block(7, 7))).toBeUndefined(); // a built-in
    expect(wb.getNameForRange(block(0, 0), s2)).toBe('Other');
  });
});

describe('defined names: data', () => {
  it('getData and setData round trip, in the order of the list, and the sheet ids stay the scope', () => {
    const { wb, s1, s2 } = book();
    wb.addDefinedName({ name: 'B', refersTo: 'Sheet1!$A$1', comment: 'note', hidden: true });
    wb.addDefinedName({ name: 'A', refersTo: '0.5' });
    wb.addDefinedName({ name: 'Loc', refersTo: 'Data!$B$2:$C$3', scope: s2 });
    wb.setPrintArea(s1, 'Sheet1!$A$1:$B$2');
    const data = wb.getData();
    expect(data.names?.map((n) => n.name)).toEqual(['A', 'B', '_xlnm.Print_Area', 'Loc']);
    const copy = new WorkbookImpl('c', 'C');
    copy.setData(JSON.parse(JSON.stringify(data)));
    expect(copy.getData().names).toEqual(data.names);
    expect(copy.getDefinedName('Loc', s2)?.refersTo).toBe('Data!$B$2:$C$3');
    expect(copy.getData().names?.find((n) => n.name === 'B')).toEqual({ name: 'B', refersTo: 'Sheet1!$A$1', comment: 'note', hidden: true });
    expect(new WorkbookImpl('d', 'D').getData().names).toBeUndefined();
  });

  it('hostile names are left out, never thrown on: the wrong types, prototype-looking names, a scope that is no sheet, repeats, too many, too much text', () => {
    const { wb, s1 } = book();
    const base = wb.getData();
    const hostile: unknown[] = [
      null,
      42,
      'x',
      [],
      {},
      { name: 5, refersTo: '1' },
      { name: 'Ok', refersTo: 5 },
      { name: 'Ok', refersTo: '' },
      { name: 'A1', refersTo: '1' },
      { name: 'has space', refersTo: '1' },
      { name: 'x'.repeat(300), refersTo: '1' },
      { name: '_xlnm.Print_Area', refersTo: 'Sheet1!$A$1' }, // a built-in with no sheet
      { name: 'Local', refersTo: '1', scope: 'no-such-sheet' },
      { name: 'Local', refersTo: '1', scope: 42 },
      { name: 'Local', refersTo: '1', scope: '' },
      { name: 'Good', refersTo: '=1', hidden: 'yes', comment: 42 },
      { name: 'good', refersTo: '2' },
      { name: '__proto__', refersTo: '3' },
      { name: 'constructor', refersTo: '4' },
      { name: 'toString', refersTo: '5' },
      Object.assign(Object.create({ name: 'Inherited', refersTo: '1' }), {}),
      { name: 'Long', refersTo: '1+'.repeat(4097) },
    ];
    wb.setData({ ...base, names: hostile as WorkbookData['names'] });
    expect(wb.getDefinedNames().map((n) => `${n.name}=${n.refersTo}`)).toEqual(['constructor=4', 'Good=1', 'toString=5', '__proto__=3']);
    const f = wb.activeSheetId;
    wb.setFormula(f, 0, 0, '=constructor+toString+__proto__');
    expect(val(wb, f, 0, 0)).toBe(12);
    expect(s1).toBe(f);
    // not an array, an enormous array, and a list whose text is too much
    wb.setData({ ...base, names: { length: 5 } as unknown as WorkbookData['names'] });
    expect(wb.getDefinedNames()).toEqual([]);
    const many = Array.from({ length: 60_000 }, (_, i) => ({ name: `n_${i}`, refersTo: '1' }));
    wb.setData({ ...base, names: many });
    expect(wb.getDefinedNames()).toHaveLength(20_000);
    const text = Array.from({ length: 1000 }, (_, i) => ({ name: `t_${i}`, refersTo: `${'1+'.repeat(4000)}1` }));
    wb.setData({ ...base, names: text });
    expect(wb.getDefinedNames().length).toBeLessThan(1000);
    expect(wb.getDefinedNames().length).toBeGreaterThan(100);
  });

  it('adding names stops at the limit', () => {
    const { wb } = book();
    wb.setData({ ...wb.getData(), names: Array.from({ length: 20_000 }, (_, i) => ({ name: `n_${i}`, refersTo: '1' })) });
    expect(() => wb.addDefinedName({ name: 'One_More', refersTo: '1' })).toThrow(/at most 20000/);
  });

  it('undo and redo restore names with the cells (a name added, edited and deleted is one step each)', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'N', refersTo: '1' });
    wb.setFormula(s1, 0, 0, '=N');
    wb.updateDefinedName('N', undefined, { refersTo: '2' });
    expect(val(wb, s1, 0, 0)).toBe(2);
    wb.deleteDefinedName('N');
    expect(String(val(wb, s1, 0, 0))).toMatch(/^#NAME/);
    wb.undo();
    expect(val(wb, s1, 0, 0)).toBe(2);
    wb.undo();
    expect(val(wb, s1, 0, 0)).toBe(1);
    wb.redo();
    expect(val(wb, s1, 0, 0)).toBe(2);
    wb.redo();
    expect(wb.getDefinedNames()).toEqual([]);
  });

  it('events: workbookChange with the action names', () => {
    const { wb } = book();
    const seen: unknown[] = [];
    wb.on('workbookChange', (e) => seen.push(e));
    wb.addDefinedName({ name: 'N', refersTo: '1' });
    expect(seen).toContainEqual({ type: 'workbookChange', payload: { action: 'names' } });
  });
});

describe('defined names: edges', () => {
  it('a name kept as text goes through structure edits, sheet renames and deletes, undo, and a change of other names, unchanged', () => {
    const { wb, s1, s2 } = book();
    wb.setData({ ...wb.getData(), names: [{ name: 'Odd', refersTo: 'SUM(Table1[Col])' }, { name: 'OddLocal', refersTo: 'SUM(Table1[Data])', scope: s2 }] });
    wb.setFormula(s1, 0, 0, '=1+1');
    wb.setFormula(s1, 1, 0, '=Odd');
    wb.recordHistory();
    wb.getSheet(s1).insertRows(0, 1);
    wb.renameSheet(s2, 'Renamed');
    wb.addDefinedName({ name: 'Plain', refersTo: '1' }); // binds every formula that uses a name again, and leaves =1+1 alone
    expect(wb.getDefinedNames().map((n) => `${n.name}=${n.refersTo}`)).toEqual(['Odd=SUM(Table1[Col])', 'Plain=1', 'OddLocal=SUM(Table1[Data])']);
    wb.deleteSheet(s2);
    expect(wb.getDefinedNames().map((n) => n.name)).toEqual(['Odd', 'Plain']);
    wb.undo();
    wb.undo();
    expect(wb.getDefinedNames().map((n) => n.name)).toContain('OddLocal');
  });

  it('getNameForRange: nothing without names, a name local to another sheet is not this sheet\'s, a deleted row names nothing', () => {
    const { wb, s1, s2 } = book();
    const block = (r: number, c: number) => ({ startRow: r, startCol: c, endRow: r, endCol: c });
    expect(wb.getNameForRange(block(0, 0))).toBeUndefined();
    wb.addDefinedName({ name: 'OnOne', refersTo: 'Sheet1!$A$1', scope: s1 });
    wb.addDefinedName({ name: 'Gone', refersTo: 'Sheet1!$B$2' });
    expect(wb.getNameForRange(block(0, 0), s2)).toBeUndefined();
    expect(wb.getNameForRange(block(0, 0), s1)).toBe('OnOne');
    expect(wb.getNameForRange(block(1, 1), s1)).toBe('Gone');
    wb.getSheet(s1).deleteRows(1, 1);
    expect(wb.getDefinedName('Gone')?.refersTo).toBe('#REF!');
    expect(wb.getNameForRange(block(1, 1), s1)).toBeUndefined();
  });

  it('renaming to a name in use on the same sheet says so for the sheet', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'One', refersTo: '1', scope: s1 });
    wb.addDefinedName({ name: 'Two', refersTo: '2', scope: s1 });
    expect(() => wb.updateDefinedName('One', s1, { name: 'two' })).toThrow(/already exists on this sheet/);
  });
});

describe('defined names: a sheet that is not in the workbook', () => {
  it('is refused when typed, for a name, a print area and an edit, and nothing changes', () => {
    const { wb, s1 } = book();
    expect(() => wb.addDefinedName({ name: 'Bad', refersTo: 'Nope!$A$1' })).toThrow('There is no sheet named "Nope".');
    expect(() => wb.addDefinedName({ name: 'Bad', refersTo: 'Sheet1!$A$1+Nope:Data!$A$1' })).toThrow(/no sheet named "Nope"/);
    expect(() => wb.addDefinedName({ name: 'Bad', refersTo: 'Nope!Other' })).toThrow(/no sheet named "Nope"/);
    expect(() => wb.setPrintArea(s1, 'Nope!$A$1:$B$2')).toThrow(DefinedNameError);
    wb.addDefinedName({ name: 'Ok', refersTo: 'Data!$A$1' });
    expect(() => wb.updateDefinedName('Ok', undefined, { refersTo: 'Nope!$A$1' })).toThrow(DefinedNameError);
    expect(names(wb)).toEqual(['*|Ok|Data!$A$1']);
    // the sheet's own name in another case is the sheet
    expect(wb.addDefinedName({ name: 'Case', refersTo: 'data!$A$1' }).refersTo).toBe('data!$A$1'); // (as typed)
  });

  it('is #REF! for a name read from a file, a peer or saved data (in one pass: a long definition of many missing sheets is cheap), and the name is still listed', () => {
    const { wb, s1 } = book();
    const data = wb.getData() as WorkbookData;
    const many = Array.from({ length: 100 }, (_, i) => `S${i}!$A$1`).join('+');
    wb.setData({
      ...data,
      names: [
        { name: 'One', refersTo: 'Gone!$A$1' },
        { name: 'Mixed', refersTo: 'Sheet1!$A$1+Gone!$B$2:$C$3' },
        { name: 'Span', refersTo: 'Sheet1:Gone!$A$1' },
        { name: 'Scoped', refersTo: 'Gone!Total+1' },
        { name: 'Fine', refersTo: 'Data!$A$1' },
        { name: 'Many', refersTo: many },
      ],
    });
    expect(names(wb)).toEqual(['*|Fine|Data!$A$1', '*|Many|' + Array(100).fill('#REF!').join('+'), '*|Mixed|Sheet1!$A$1+#REF!', '*|One|#REF!', '*|Scoped|#REF!+1', '*|Span|#REF!']);
    wb.setFormula(s1, 0, 0, '=One');
    expect(val(wb, s1, 0, 0)).toBe('#REF!');
    expect(wb.getDefinedName('One')?.evaluable).toBe(true);
    // (in the arguments of a call too: only the reference that names the missing sheet goes)
    wb.setData({ ...data, names: [{ name: 'Call', refersTo: 'SUM(Gone!$A$1:$A$2,Data!$A$1)*2' }] });
    expect(names(wb)).toEqual(['*|Call|SUM(#REF!,Data!$A$1)*2']);
  });
});

describe('defined names: INDIRECT reads names as Excel does', () => {
  it('INDIRECT("Total") is the name\'s cell or range, the sheet\'s own name wins, and a constant, a missing, a text-only or a deleted name is #REF!', () => {
    const { wb, s1, s2 } = book();
    [1, 2, 3].forEach((v, i) => wb.setCellValue(s1, i, 0, v));
    wb.setCellValue(s2, 0, 0, 100);
    wb.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Block', refersTo: 'Sheet1!$A$1:$A$3' });
    wb.addDefinedName({ name: 'Total', refersTo: 'Data!$A$1', scope: s2 });
    wb.addDefinedName({ name: 'Rate', refersTo: '0.5' });
    wb.addDefinedName({ name: 'Calc', refersTo: 'OFFSET(Sheet1!$A$1,1,0,2,1)' });
    wb.addDefinedName({ name: 'Alias', refersTo: 'Block' });
    wb.addDefinedName({ name: 'Gone', refersTo: 'Extra!$A$1' });
    wb.addDefinedName({ name: 'Odd', refersTo: 'Sheet1!$A$1:$A$3,Sheet1!$B$1' }); // a union: not a reference INDIRECT reads
    const f = (row: number, text: string, sheet = s1) => {
      wb.setFormula(sheet, row, 3, text);
      return val(wb, sheet, row, 3);
    };
    expect(f(0, '=INDIRECT("Total")')).toBe(1);
    expect(f(1, '=INDIRECT("total")')).toBe(1);
    expect(f(2, '=SUM(INDIRECT("Block"))')).toBe(6);
    expect(f(3, '=SUM(INDIRECT("Calc"))')).toBe(5);
    expect(f(4, '=SUM(INDIRECT("Alias"))')).toBe(6);
    expect(f(5, '=INDIRECT("Total")', s2)).toBe(100); // the sheet's own name
    expect(f(6, '=INDIRECT(" Total ")')).toBe(1);
    expect(f(7, '=INDIRECT("Rate")')).toBe('#REF!');
    expect(f(8, '=INDIRECT("Nothing")')).toBe('#REF!');
    expect(f(9, '=INDIRECT("A1")')).toBe(1); // a cell address is still a cell address
    expect(f(10, '=INDIRECT("__proto__")')).toBe('#REF!');
    expect(f(11, '=INDIRECT("Odd")')).toBe('#REF!');
    // text a name's definition cannot be read from: kept as text, not a reference
    wb.setData({ ...(wb.getData() as WorkbookData), names: [...(wb.getData() as WorkbookData).names!, { name: 'Text', refersTo: 'SUM(Table1[Col])' }] });
    expect(f(12, '=INDIRECT("Text")')).toBe('#REF!');
    // a reference of the name that is gone (its row was deleted)
    wb.addDefinedName({ name: 'Cell', refersTo: 'Sheet1!$A$5' });
    expect(f(13, '=INDIRECT("Cell")')).toBe(0); // (blank)
    wb.getSheet(s1).deleteRows(4, 1);
    expect(val(wb, s1, 12, 3)).toBe('#REF!');
    // the cell follows an edit of what the name refers to (INDIRECT is recalculated on every pass)
    wb.updateDefinedName('Total', undefined, { refersTo: 'Sheet1!$A$2' });
    expect(val(wb, s1, 0, 3)).toBe(2);
  });

  it('a name that reads itself through INDIRECT ends in #REF!, not in a stack overflow', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'Loop', refersTo: 'INDIRECT("Loop")' });
    wb.setFormula(s1, 0, 0, '=INDIRECT("Loop")');
    expect(val(wb, s1, 0, 0)).toBe('#REF!');
    wb.addDefinedName({ name: 'Ping', refersTo: 'INDIRECT("Pong")' });
    wb.addDefinedName({ name: 'Pong', refersTo: 'INDIRECT("Ping")' });
    wb.setFormula(s1, 1, 0, '=SUM(INDIRECT("Ping"))');
    expect(val(wb, s1, 1, 0)).toBe('#REF!');
  });
});

describe('the dependency graph after an undo', () => {
  it('is rebuilt for a cell that has a formula tree and no text of it (the graph is given an empty text for it)', () => {
    const { wb, s1 } = book();
    wb.setFormula(s1, 0, 0, '=1+1');
    wb.getSheet(s1).setCell(0, 0, { formula: undefined, formulaAst: wb.getCell(s1, 0, 0)?.formulaAst });
    expect(wb.getCell(s1, 0, 0)?.formula).toBeUndefined();
    wb.addDefinedName({ name: 'Step', refersTo: '1' }); // (a step of its own in the history: it holds the cell as it is now)
    expect(wb.undo()).toBe(true);
    expect(wb.getDefinedName('Step')).toBeUndefined();
    expect(wb.getCell(s1, 0, 0)?.formulaAst).toBeDefined();
    expect(val(wb, s1, 0, 0)).toBe(2);
  });
});
