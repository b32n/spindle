// Conditional format rules for the tests (S17): one rule of every kind, built the way an import builds them (ranges at the ids of the sheet's lines, formulas as trees relative to the first range's top left).

import type { CfFormat, CfFormula, CfKind, CfRule, CfValue } from '../conditional-format';
import { toStableAst } from '../formula-parser/stable-ast';
import { sanitizeStableAst } from '../formula-parser/stable-ast-sanitize';
import type { WorkbookImpl } from '../workbook';
import type { SheetImpl } from '../sheet';
import type { MergedRegion } from '../types';

/** A range at the ids of the sheet's lines (made when a line has none). */
export const region = (sheet: SheetImpl, r1: number, c1: number, r2: number, c2: number): MergedRegion => ({
  startRowId: sheet.ensureRowId(r1),
  startColId: sheet.ensureColId(c1),
  endRowId: sheet.ensureRowId(r2),
  endColId: sheet.ensureColId(c2),
});

/** A formula the engine can keep, relative to the cell `(row, col)` of the sheet, as an import makes it: its text and its tree. */
export function formula(wb: WorkbookImpl, sheet: SheetImpl, text: string, row = 0, col = 0): CfFormula {
  const parsed = wb._parseFormula(`=${text}`, row, col);
  return { text, ast: sanitizeStableAst(toStableAst(parsed.ast, wb._sheetResolver(), sheet, row, col)) };
}

export const FORMAT: CfFormat = { bold: true, fontColor: '#9c0006', backgroundColor: '#ffc7ce', borderBottom: { style: 'thin', color: '#000000' }, numberFormat: '0.00' };

/** One rule of each kind on `A1:A10` (rows 0 to 9 of column 0), ids `r00001`.. in the order of the kinds, priorities 1.. */
export function everyKind(wb: WorkbookImpl, sheet: SheetImpl, ranges: MergedRegion[] = [region(sheet, 0, 0, 9, 0)]): CfRule[] {
  const f = (text: string): CfFormula => formula(wb, sheet, text, sheet.getRowIndex(ranges[0].startRowId) ?? 0, sheet.getColIndex(ranges[0].startColId) ?? 0);
  const num = (value: number, type: 'num' | 'percent' | 'percentile' = 'num'): CfValue => ({ type, value });
  const kinds: Array<CfKind & { stopIfTrue?: true; format?: CfFormat; raw?: string; pivot?: true }> = [
    { kind: 'cellIs', operator: 'greaterThan', formulas: [f('7')], format: FORMAT },
    { kind: 'cellIs', operator: 'between', formulas: [f('B1'), f('$B$2+1')], format: FORMAT },
    { kind: 'expression', formula: f('MOD(A1,2)=0'), stopIfTrue: true, format: { italic: true } },
    { kind: 'expression', formula: f('ISBLANK(A1)'), fileType: 'containsBlanks' },
    { kind: 'top10', rank: 3, bottom: true, percent: true },
    { kind: 'aboveAverage', below: true, equalAverage: true, stdDev: 2 },
    { kind: 'duplicateValues', unique: true, format: { underline: true, underlineKind: 'double' } },
    { kind: 'containsText', match: 'beginsWith', text: 'Ab "c"' },
    { kind: 'timePeriod', period: 'thisWeek' },
    { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#f8696b' }, { value: num(50, 'percentile'), color: '#ffeb84' }, { value: { type: 'max' }, color: '#63be7b' }] },
    { kind: 'dataBar', min: { type: 'formula', formula: f('B1') }, max: num(100), color: '#638ec6', minLength: 10, maxLength: 90, showValue: false },
    { kind: 'iconSet', iconSet: '3Arrows', thresholds: [num(0, 'percent'), { ...num(33, 'percent'), gte: false }, num(67, 'percent')], reverse: true, percent: false },
    // (a rule the editor keeps as written: the rules of a pivot table's block are, and a file writes it back as that)
    { kind: 'opaque', pivot: true, raw: '<cfRule type="expression"><formula>A1&gt;0</formula></cfRule>' },
  ];
  return kinds.map((kind, i) => ({ ...kind, id: `r${String(i + 1).padStart(5, '0')}`, ranges, priority: i + 1 }) as CfRule);
}
