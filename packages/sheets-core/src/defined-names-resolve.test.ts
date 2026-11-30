import { WorkbookImpl } from './workbook';
import { DefinedNameError, expandNames } from './defined-names';

function book(): { wb: WorkbookImpl; s1: string; s2: string } {
  const wb = new WorkbookImpl('b', 'B');
  const s1 = wb.activeSheetId;
  const s2 = wb.addSheet('Data').id;
  return { wb, s1, s2 };
}
const val = (wb: WorkbookImpl, sheet: string, r: number, c: number) => wb.getCellCalculatedValue(sheet, r, c);

describe('defined names: resolution', () => {
  it('resolves a reference name, a constant and a formula name', () => {
    const { wb, s1, s2 } = book();
    wb.setCellValue(s1, 0, 0, 10);
    wb.setCellValue(s1, 1, 0, 20);
    wb.addDefinedName({ name: 'Total', refersTo: 'Sheet1!$A$1' });
    wb.addDefinedName({ name: 'Rate', refersTo: '0.5' });
    wb.addDefinedName({ name: 'Doubled', refersTo: 'Sheet1!$A$1*2' });
    wb.addDefinedName({ name: 'Col', refersTo: 'Sheet1!$A$1:$A$2' });
    wb.setFormula(s1, 0, 2, '=Total+1');
    wb.setFormula(s1, 1, 2, '=Rate*10');
    wb.setFormula(s1, 2, 2, '=Doubled');
    wb.setFormula(s2, 0, 0, '=SUM(Col)');
    expect(val(wb, s1, 0, 2)).toBe(11);
    expect(val(wb, s1, 1, 2)).toBe(5);
    expect(val(wb, s1, 2, 2)).toBe(20);
    expect(val(wb, s2, 0, 0)).toBe(30);
    wb.setCellValue(s1, 0, 0, 100);
    expect(val(wb, s1, 0, 2)).toBe(101);
    expect(val(wb, s2, 0, 0)).toBe(120);
  });

  it('a formula typed before the name exists picks it up', () => {
    const { wb, s1 } = book();
    wb.setFormula(s1, 0, 0, '=Later+1');
    expect(val(wb, s1, 0, 0)).toBe('#NAME? Name Later not found');
    wb.addDefinedName({ name: 'Later', refersTo: '41' });
    expect(val(wb, s1, 0, 0)).toBe(42);
    wb.deleteDefinedName('LATER');
    expect(String(val(wb, s1, 0, 0))).toMatch(/^#NAME/);
    expect(wb.undo()).toBe(true);
    expect(val(wb, s1, 0, 0)).toBe(42);
  });

  it('refuses bad names', () => {
    const { wb } = book();
    for (const name of ['A1', 'R1C1', 'R', 'c', '1abc', 'a b', '', '_xlnm.Print_Area', 'TRUE', 'x'.repeat(256)]) {
      expect(() => wb.addDefinedName({ name, refersTo: '1' })).toThrow(DefinedNameError);
    }
    wb.addDefinedName({ name: 'Ok', refersTo: '1' });
    expect(() => wb.addDefinedName({ name: 'OK', refersTo: '2' })).toThrow(/already exists/);
    expect(() => wb.addDefinedName({ name: 'Bad', refersTo: '1+' })).toThrow(DefinedNameError);
  });
});

describe('defined names: cycles are not depth', () => {
  // `expandNames` stops a cycle by the chain of names being expanded, and a runaway chain by a depth of 32: only the first is a cycle, and it is
  // seen at once (the number of definitions read is the proof: a cycle of two reads two, never thirty-two)
  it('a cycle of two names is read twice and stays #NAME?; a self-reference once; a chain that is not a cycle is read to its end', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'Ping', refersTo: '1' });
    wb.addDefinedName({ name: 'Pong', refersTo: 'Ping+1' });
    wb.addDefinedName({ name: 'Self', refersTo: '1' });
    wb.addDefinedName({ name: 'End', refersTo: '5' });
    wb.addDefinedName({ name: 'Mid', refersTo: 'End+1' });
    wb.addDefinedName({ name: 'Top', refersTo: 'Mid+1' });
    const ctx = (wb as unknown as { nameContext(r: unknown): import('./defined-names').NameExpansionContext }).nameContext((wb as unknown as { buildSheetResolver(): unknown }).buildSheetResolver());
    // (a definition may use a name that uses it: the names are made cyclic by editing; every formula that uses one is #NAME?)
    wb.updateDefinedName('Ping', undefined, { refersTo: 'Pong+1' });
    wb.updateDefinedName('Self', undefined, { refersTo: 'Self+1' });
    const count = (formula: string): { reads: number; root: string } => {
      const parsed = (wb as unknown as { formulaParser: { parse(f: string): { ast: import('./formula-parser/types').ParsedFormulaNode } } }).formulaParser.parse(formula);
      let reads = 0;
      const counting = { ...ctx, numeric: (entry: Parameters<typeof ctx.numeric>[0]) => (reads++, ctx.numeric(entry)) };
      const out = expandNames(parsed.ast, s1, counting);
      return { reads, root: JSON.stringify(out).includes('"type":"variable"') ? 'name' : 'expanded' };
    };
    expect(count('Ping')).toEqual({ reads: 2, root: 'name' });
    expect(count('Self')).toEqual({ reads: 1, root: 'name' });
    expect(count('Top')).toEqual({ reads: 3, root: 'expanded' });
    wb.setFormula(s1, 0, 0, '=Ping');
    expect(String(val(wb, s1, 0, 0))).toMatch(/^#NAME/);
    wb.setFormula(s1, 1, 0, '=Top');
    expect(val(wb, s1, 1, 0)).toBe(7);
  });

  it('a chain of 40 names that is not a cycle is cut at the depth of 32 and stays #NAME?', () => {
    const { wb, s1 } = book();
    wb.addDefinedName({ name: 'Link_0', refersTo: '1' });
    for (let i = 1; i < 40; i++) wb.addDefinedName({ name: `Link_${i}`, refersTo: `Link_${i - 1}+1` });
    wb.setFormula(s1, 0, 0, '=Link_30');
    expect(val(wb, s1, 0, 0)).toBe(31);
    wb.setFormula(s1, 1, 0, '=Link_39');
    expect(String(val(wb, s1, 1, 0))).toMatch(/^#NAME/);
  });
});
