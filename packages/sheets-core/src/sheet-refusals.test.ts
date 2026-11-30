import { WorkbookImpl } from './workbook';

/** Everything an operation that is refused must leave alone. */
function state(wb: WorkbookImpl) {
  return {
    order: wb.getSheetNames(),
    ids: [...wb.sheets.keys()],
    active: wb.activeSheetId,
    visibility: [...wb.sheets.values()].map((s) => s.config.visibility),
    cells: [...wb.sheets.values()].map((s) => [...s.entries()].map(([r, c, cell]) => [r, c, cell.value, cell.formula])),
    canUndo: wb.canUndo(),
  };
}

/** One visible sheet and two hidden, with a 3D reference over all three in a hidden one. */
function build() {
  const wb = new WorkbookImpl('w', 'W');
  const a = wb.getSheet(undefined).id;
  const b = wb.addSheet('Two').id;
  const c = wb.addSheet('Three').id;
  const first = wb.getSheet(a).name;
  wb.setCellValue(a, 0, 0, 100);
  wb.setCellValue(b, 0, 0, 10);
  wb.setCellValue(c, 0, 0, 200);
  wb.setFormula(b, 1, 1, `=SUM(${first}:Three!A1)`);
  wb.setSheetVisibility(b, 'hidden');
  wb.setSheetVisibility(c, 'hidden');
  return { wb, a, b, c, first };
}

describe('a refused operation changes nothing', () => {
  it('deleting the last visible sheet leaves the 3D references, the values, the order and the active sheet as they were', () => {
    const { wb, a, b, first } = build();
    const before = state(wb);
    expect(wb.getCell(b, 1, 1)?.value).toBe(310);
    expect(() => wb.deleteSheet(a)).toThrow('Cannot delete the last visible sheet');
    expect(state(wb)).toEqual(before);
    expect(wb.getCell(b, 1, 1)?.formula).toBe(`=SUM(${first}:Three!A1)`);
    expect(wb.getCell(b, 1, 1)?.value).toBe(310);
    wb.setCellValue(a, 0, 0, 100);
    expect(wb.getCell(b, 1, 1)?.value).toBe(310);
  });

  it('deleting the only sheet, or an unknown one, changes nothing', () => {
    const { wb } = build();
    const before = state(wb);
    expect(() => wb.deleteSheet('nope')).toThrow('Sheet not found');
    expect(state(wb)).toEqual(before);
    const single = new WorkbookImpl('s', 'S');
    single.setCellValue(undefined, 0, 0, 1);
    const one = state(single);
    expect(() => single.deleteSheet(single.activeSheetId)).toThrow('Cannot delete the last sheet');
    expect(state(single)).toEqual(one);
  });

  it('hiding the last visible sheet (hidden or very hidden), or an unknown one, changes nothing', () => {
    const { wb, a } = build();
    const before = state(wb);
    expect(() => wb.setSheetVisibility(a, 'hidden')).toThrow('Cannot hide the last visible sheet');
    expect(() => wb.setSheetVisibility(a, 'veryHidden')).toThrow('Cannot hide the last visible sheet');
    expect(() => wb.setSheetVisibility('nope', 'hidden')).toThrow('Sheet not found');
    expect(state(wb)).toEqual(before);
  });

  it('an unknown visibility, an unknown active sheet and a rename of an unknown sheet change nothing', () => {
    const { wb, a } = build();
    const before = state(wb);
    wb.setSheetVisibility(a, 'bogus' as never);
    expect(() => wb.setActiveSheet('nope')).toThrow('Sheet not found');
    expect(() => wb.renameSheet('nope', 'X')).toThrow('Sheet not found');
    expect(state(wb)).toEqual(before);
  });

  it('a delete that is allowed still shrinks the 3D reference (the guard did not move the rewrite away)', () => {
    const { wb, b, c, first } = build();
    wb.setSheetVisibility(b, 'visible');
    wb.deleteSheet(wb.getSheetIdByName(first)!);
    expect(wb.getCell(b, 1, 1)?.formula).toBe('=SUM(Two:Three!A1)');
    expect(wb.getCell(b, 1, 1)?.value).toBe(210);
    expect(wb.getVisibleSheetIds()).toEqual([b]);
    expect(wb.sheets.has(c)).toBe(true);
  });
});
