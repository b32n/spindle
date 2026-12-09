import { WorkbookImpl } from '@b32nio/spindle-sheets-core';
import type { CfRule, SheetImpl } from '@b32nio/spindle-sheets-core';
import { cfChanged, cfPainterFor, cfSeenNow } from './cfPainter';

// What the grid decides about the painter of a sheet's conditional formats (S17), with the real workbook: a sheet with no rule has no painter (the renderer's state has no `conditional`: one undefined check), a sheet
// with some has one, and the grid is told to paint again when the painter could not give every cell its format in one frame.

function sheetWithRule(): { wb: WorkbookImpl; sheet: SheetImpl; rule: CfRule } {
  const wb = new WorkbookImpl('wb', 'WB');
  const sheet = wb.getSheet() as SheetImpl;
  const rows = [0, 1, 2].map((r) => sheet.ensureRowId(r));
  const cols = [sheet.ensureColId(0), sheet.ensureColId(1)];
  wb.setCellValue(undefined, 0, 0, 1);
  const rule = { id: 'r00001', kind: 'duplicateValues', priority: 1, ranges: [{ startRowId: rows[0], startColId: cols[0], endRowId: rows[2], endColId: cols[1] }], format: { bold: true } } as CfRule;
  return { wb, sheet, rule };
}

describe('cfPainterFor', () => {
  it('has no painter for a sheet without rules, and one for a sheet with some', () => {
    const { wb, sheet, rule } = sheetWithRule();
    expect(cfPainterFor(wb, sheet, () => undefined)).toBeUndefined();
    wb.setConditionalFormats(sheet.id, [rule]);
    expect(cfPainterFor(wb, sheet, () => undefined)).toBeDefined();
    wb.setConditionalFormats(sheet.id, undefined);
    expect(cfPainterFor(wb, sheet, () => undefined)).toBeUndefined();
  });

  it('the painter formats the cells of the sheet, and calls the repaint it was given when a frame left cells without their format', () => {
    let repaints = 0;
    const { wb, sheet, rule } = sheetWithRule();
    wb.setCellValue(undefined, 1, 0, 1);
    wb.setConditionalFormats(sheet.id, [rule]);
    const painter = cfPainterFor(wb, sheet, () => void repaints++);
    painter?.begin();
    expect(painter?.resolve(0, 0)?.style).toEqual({ bold: true });
    expect(repaints).toBe(0);
    // a frame has room for at most 30,000 cells: ask for 31,000 different ones
    painter?.begin();
    for (let c = 0; c < 31; c++) for (let r = 0; r < 1000; r++) painter?.resolve(r, c);
    expect(repaints).toBe(1);
    expect(painter?.status.overBudget).toBeGreaterThan(0);
  });
});

describe('cfChanged', () => {
  it('is true when the sheet’s rules appeared or went, or the painter’s version moved, and false otherwise (a sheet without rules never changes)', () => {
    const { wb, sheet, rule } = sheetWithRule();
    const none = cfSeenNow(sheet, undefined);
    expect(none).toEqual({ rules: false, version: undefined });
    // (no rules, no painter: an event of the workbook changes nothing the grid shows)
    expect(cfChanged(none, sheet, undefined)).toBe(false);
    wb.setConditionalFormats(sheet.id, [rule]);
    const painter = cfPainterFor(wb, sheet, () => undefined);
    expect(cfChanged(none, sheet, painter)).toBe(true);
    const seen = cfSeenNow(sheet, painter);
    expect(seen.rules).toBe(true);
    expect(cfChanged(seen, sheet, painter)).toBe(false);
    // (the painter says what it gives could differ: a cell it reads changed)
    wb.setCellValue(undefined, 2, 0, 5);
    expect(cfChanged(seen, sheet, painter)).toBe(true);
    // (the rules went while the grid still had a painter)
    wb.setConditionalFormats(sheet.id, undefined);
    expect(cfChanged(cfSeenNow(sheet, painter), sheet, undefined)).toBe(true);
  });
});
