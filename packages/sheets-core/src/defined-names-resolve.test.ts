import { WorkbookImpl } from './workbook';
import { DefinedNameError } from './defined-names';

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
