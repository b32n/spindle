import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { ImportLossItem, SpreadsheetDataValidation } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_DV_FORMULA_CHARS, MAX_DV_RULES_ROOM, dvFormulasOf, inlineListText, type DvRule } from '../data-validation';
import { renderStableAst } from '../formula-parser/stable-ast';
import type { SheetImpl } from '../sheet';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { dvCutItem, exportDvRules, importDvRules, mapDvFormulaTexts, roomDvItem } from './xlsx-data-validation';

// Data validations through the real io: a file opened, written and opened again holds the same rules; what the editor cannot keep is told; the loss detector and the import agree.

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
const sheetOf = (wb: WorkbookImpl, index = 0): SheetImpl => [...wb.sheets.values()][index] as SheetImpl;
async function opened(bytes: Uint8Array): Promise<{ wb: WorkbookImpl; loss: ImportLossItem[]; warnings: string[] }> {
  const wb = new WorkbookImpl('wb', 'WB');
  const { loss, warnings } = await importFromXlsx(bytes, wb);
  return { wb, loss: loss.items, warnings };
}
const item = (items: ImportLossItem[], id: string): ImportLossItem | undefined => items.find((i) => i.id === id);
const R = (r1: number, c1: number, r2: number, c2: number) => ({ startRow: r1, startCol: c1, endRow: r2, endCol: c2 });

/** A rule as the file would say it, whatever the ids: the formulas as text where they are now, the ranges as numbers, and nothing that is the model's own. */
function plain(wb: WorkbookImpl, sheet: SheetImpl): unknown[] {
  return sheet.getDataValidations().map(({ rule, ranges }) => {
    const { id: _id, ranges: _ranges, anchor: _anchor, formula1, formula2, ...rest } = rule;
    const text = (f: DvRule['formula1']): string | undefined => (f === undefined ? undefined : f.ast === undefined ? f.text : renderStableAst(f.ast, wb._sheetResolver(), sheet).slice(1));
    return { ...rest, ...(formula1 === undefined ? {} : { f1: text(formula1) }), ...(formula2 === undefined ? {} : { f2: text(formula2) }), at: ranges.map((r) => [r.startRow, r.startCol, r.endRow, r.endCol]) };
  });
}
async function fileWith(list: SpreadsheetDataValidation[], extra: object = {}): Promise<Uint8Array> {
  return exportXlsx({ sheets: [{ name: 'S', cells: new Map(), dataValidations: list, ...extra }] });
}

describe('opening dv-rules.xlsx', () => {
  it('every rule is a rule of the model in the order of the file, with its type, operator, flags and messages, and nothing is reported', async () => {
    const { wb, loss, warnings } = await opened(load('dv-rules.xlsx'));
    expect(loss.filter((i) => i.id.startsWith('xlsx.dv') || i.id === 'xlsx.dataValidation' || i.id === 'xlsx.package.sizeLimit')).toEqual([]);
    expect(warnings.filter((w) => /data validation/i.test(w))).toEqual([]);
    const sheet = sheetOf(wb);
    expect(sheet.getDvRules().map((r) => [r.id, r.type, r.operator])).toEqual([
      ['v00001', 'list', undefined],
      ['v00002', 'list', undefined],
      ['v00003', 'list', undefined],
      ['v00004', 'list', undefined],
      ['v00005', 'whole', 'between'],
      ['v00006', 'decimal', 'greaterThanOrEqual'],
      ['v00007', 'date', 'greaterThan'],
      ['v00008', 'time', 'lessThan'],
      ['v00009', 'textLength', 'lessThanOrEqual'],
      ['v00010', 'custom', undefined],
      ['v00011', 'custom', undefined],
      ['v00012', 'list', undefined],
      ['v00013', 'whole', 'notBetween'],
      ['v00014', 'none', undefined],
      ['v00015', 'list', undefined],
    ]);
    const rules = sheet.getDvRules();
    // the list typed in is its items, not a formula; the others are trees relative to the first cell of their range
    expect(rules[0]).toMatchObject({ items: ['Yes', 'No', 'Maybe'], allowBlank: true, showInputMessage: true, showErrorMessage: true, errorTitle: 'Not in the list', error: 'Pick Yes, No or Maybe.', promptTitle: 'Answer', prompt: 'Pick one of the three.' });
    expect(rules[0].formula1).toBeUndefined();
    expect(dvFormulasOf(rules[1])[0].ast).toBeDefined();
    expect(rules[5]).toMatchObject({ errorStyle: 'warning' });
    expect(rules[6]).toMatchObject({ errorStyle: 'information' });
    expect(rules[11]).toMatchObject({ hideDropDown: true, items: ['One', 'Two'] });
    expect(rules[12]).toMatchObject({ imeMode: 'off', errorStyle: 'information' });
    expect(rules[14].ranges).toHaveLength(2);
    expect(sheet.getDvSettings()).toEqual({ xWindow: 12, yWindow: 34 });
    expect(sheetOf(wb, 2).getDvSettings()).toEqual({ disablePrompts: true });
    for (const rule of rules) expect(rule.anchor).toEqual({ rowId: rule.ranges[0].startRowId, colId: rule.ranges[0].startColId });
  });

  it('enforces them: a typed list, a list from a range, a name and another sheet, bounds, a custom formula, through the real checker', async () => {
    const { wb } = await opened(load('dv-rules.xlsx'));
    const c = wb.getDvChecker(sheetOf(wb).id);
    const bad = (row: number, col: number, text: string): boolean => c.check(row, col, text).ok === false;
    expect([bad(1, 0, 'Yes'), bad(1, 0, 'Perhaps'), bad(1, 0, '')]).toEqual([false, true, false]);
    expect([bad(1, 1, 'banana'), bad(1, 1, 'Fig')]).toEqual([false, true]);
    expect([bad(1, 2, 'Cherry'), bad(1, 2, 'Fig')]).toEqual([false, true]);
    expect([bad(1, 3, 'green'), bad(1, 3, 'Yellow')]).toEqual([false, true]);
    expect([bad(1, 4, '5'), bad(1, 4, '11'), bad(1, 4, '2.5')]).toEqual([false, true, true]);
    expect(c.check(1, 5, '0.1')).toMatchObject({ ok: false, style: 'warning' });
    expect(c.check(1, 6, '2020-01-01')).toMatchObject({ ok: false, style: 'information' });
    expect([bad(1, 7, '12:00 PM'), bad(1, 7, '9:00')]).toEqual([true, false]);
    expect([bad(1, 8, '12345678'), bad(1, 8, '123456789')]).toEqual([false, true]);
    expect([bad(1, 9, '12'), bad(1, 9, 'x')]).toEqual([false, true]);
    expect(c.check(1, 10, 'taken')).toMatchObject({ ok: false, message: 'Already used.' });
    expect(bad(1, 10, 'new')).toBe(false);
    expect(c.options(1, 11)).toBeUndefined();
    expect(c.options(1, 0)).toMatchObject({ options: ['Yes', 'No', 'Maybe'] });
    expect(c.options(1, 3)).toMatchObject({ options: ['Red', 'Green', 'Blue'] });
    expect(c.prompt(1, 0)).toEqual({ title: 'Answer', message: 'Pick one of the three.' });
    expect(c.prompt(1, 13)).toEqual({ title: 'Note', message: 'Anything goes here.' });
    expect(wb.getDvChecker(sheetOf(wb, 2).id).prompt(1, 0)).toBeUndefined();
    expect(c.options(1, 14)).toMatchObject({ options: ['x', 'y'] });
    expect(c.options(4, 14)).toBeUndefined();
    expect(c.options(5, 14)).toMatchObject({ options: ['x', 'y'] });
  });

  it('writes the rules back to the same rules: open, write, open again', async () => {
    const first = await opened(load('dv-rules.xlsx'));
    const warnings: string[] = [];
    const bytes = await exportToXlsx(first.wb, { onWarning: (m: string) => void warnings.push(m) });
    expect(warnings.filter((w) => /xlsx\.dv/.test(w))).toEqual([]);
    const second = await opened(bytes);
    for (const i of [0, 1, 2]) {
      expect(plain(second.wb, sheetOf(second.wb, i))).toEqual(plain(first.wb, sheetOf(first.wb, i)));
      expect(sheetOf(second.wb, i).getDvSettings()).toEqual(sheetOf(first.wb, i).getDvSettings());
    }
    expect(second.loss.filter((l) => l.id.startsWith('xlsx.dv'))).toEqual([]);
  });

  it('follows the rows and columns: a rule moves down with an inserted row, and its relative formula keeps reading its own cell', async () => {
    const { wb } = await opened(load('dv-rules.xlsx'));
    const sheet = sheetOf(wb);
    sheet.insertRows(0, 2);
    const moved = plain(wb, sheet) as Array<{ at: number[][]; f1?: string }>;
    expect(moved[9].at).toEqual([[3, 9, 6, 9]]);
    expect(moved[9].f1).toBe('ISNUMBER(J4)');
    const out = exportDvRules(sheet, wb._sheetResolver()) as SpreadsheetDataValidation[];
    expect(out[9]).toMatchObject({ ranges: [R(3, 9, 6, 9)], formula1: 'ISNUMBER(J4)' });
    expect(out[0].formula1).toBe('"Yes,No,Maybe"');
  });
});

describe('opening dv-kept.xlsx', () => {
  it('keeps what the editor cannot calculate as written and says so, enforces the rest, and keeps the Excel 2010 form with the sheet’s extensions', async () => {
    const { wb, loss } = await opened(load('dv-kept.xlsx'));
    expect(item(loss, 'xlsx.dataValidation')).toMatchObject({ count: 2, state: 'kept', where: ['Kept'] });
    expect(item(loss, 'xlsx.dv.crossSheet')).toMatchObject({ count: 1, state: 'kept' });
    const rules = sheetOf(wb).getDvRules();
    expect(rules).toHaveLength(3);
    expect(rules[1].formula1).toEqual({ text: 'SPINDLE_NO_SUCH_FUNCTION($A$1)' });
    expect(rules[2].formula1).toEqual({ text: 'SPINDLE_NO_SUCH_FUNCTION(C2)>1' });
    const c = wb.getDvChecker(sheetOf(wb).id);
    expect(c.check(1, 0, 'Maybe').ok).toBe(false);
    expect(c.check(1, 1, 'anything')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(c.check(1, 2, 'anything')).toMatchObject({ ok: true, note: 'unevaluable' });
    // written back: the rules as they came, the extension list with them, and the export tells of the Excel 2010 form
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m: string) => void warnings.push(m) });
    expect(warnings.some((w) => w.startsWith('xlsx.dv.crossSheet: sheet "Kept": 1 data validation(s)'))).toBe(true);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(xml).toContain('<formula1>SPINDLE_NO_SUCH_FUNCTION($A$1)</formula1>');
    expect(xml).toContain('x14:dataValidation');
    const again = await opened(bytes);
    expect(item(again.loss, 'xlsx.dataValidation')?.count).toBe(2);
    expect(item(again.loss, 'xlsx.dv.crossSheet')?.count).toBe(1);
  });
});

describe('opening dv-hostile.xlsx', () => {
  it('keeps the rules that are valid, leaves out the others and tells each count, in file order, and cuts to the limits', async () => {
    const { wb, loss, warnings } = await opened(load('dv-hostile.xlsx'));
    const sheet = sheetOf(wb);
    expect(item(loss, 'xlsx.dv.unsupported')).toMatchObject({ count: 7, state: 'lost' });
    expect(item(loss, 'xlsx.dv.messageCut')).toMatchObject({ count: 1, state: 'approximated' });
    // (the formula over the editor's bound: the host's cut, counted under the package size limit)
    expect(loss.filter((l) => l.id === 'xlsx.package.sizeLimit').map((l) => l.count)).toEqual([1]);
    expect(warnings.some((w) => /data validation/.test(w))).toBe(true);
    const rules = sheet.getDvRules();
    // (the rule with long messages, two lists by name, the 500 cells, the whole sheet, and the 300 rules of one cell each)
    expect(rules).toHaveLength(1 + 2 + 1 + 1 + 300);
    expect(rules[0]).toMatchObject({ errorTitle: 't'.repeat(32), error: 'e'.repeat(255), promptTitle: 'p'.repeat(32), prompt: 'q'.repeat(255) });
    // a name called __proto__ is a name like any other
    const c = wb.getDvChecker(sheet.id);
    expect(c.options(1, 3)?.options).toEqual(['1', '2', '3', '4', '5']);
    expect(c.options(5, 3)?.options).toEqual(['1', '2', '3']);
    expect(({} as Record<string, unknown>).options).toBeUndefined();
    // written and read again, the same
    const bytes = await exportToXlsx(wb);
    const again = await opened(bytes);
    expect(sheetOf(again.wb).getDvRules()).toHaveLength(rules.length);
  });
});

describe('importing and exporting the model', () => {
  const host = async (): Promise<{ wb: WorkbookImpl; sheet: SheetImpl; host: Parameters<typeof importDvRules>[2] }> => {
    const wb = new WorkbookImpl('w', 'W');
    return { wb, sheet: wb.getSheet() as SheetImpl, host: { parse: (f, r, c) => wb._parseFormula(f, r, c), resolver: wb._sheetResolver(), fromFile: (t) => t } };
  };

  it('imports a list typed in as items, a reference as a tree, a formula the engine cannot calculate as text, in the order of the file with ids that sort in that order', async () => {
    const { sheet, host: h } = await host();
    const list: SpreadsheetDataValidation[] = [
      { ranges: [R(0, 0, 4, 0)], type: 'list', formula1: '"a,b"' },
      { ranges: [R(0, 1, 4, 1)], type: 'list', formula1: '$D$1:$D$3', hideDropDown: true },
      { ranges: [R(0, 2, 4, 2)], type: 'custom', formula1: 'NOSUCHFUNCTION(C1)' },
      { ranges: [R(0, 3, 0, 3)], type: 'whole', operator: 'between', formula1: '1', formula2: '2', allowBlank: true, errorStyle: 'warning', imeMode: 'on', showInputMessage: true, showErrorMessage: true, errorTitle: 'T', error: 'E', promptTitle: 'PT', prompt: 'P' },
      { ranges: [], type: 'none' },
    ];
    const { rules, cut } = importDvRules(list, sheet, h);
    expect(cut).toBe(0);
    expect(rules.map((r) => r.id)).toEqual(['v00001', 'v00002', 'v00003', 'v00004']);
    expect(rules[0].items).toEqual(['a', 'b']);
    expect(rules[1].formula1?.ast).toBeDefined();
    expect(rules[1].hideDropDown).toBe(true);
    expect(rules[2].formula1).toEqual({ text: 'NOSUCHFUNCTION(C1)' });
    expect(rules[3]).toMatchObject({ operator: 'between', allowBlank: true, errorStyle: 'warning', imeMode: 'on', showInputMessage: true, showErrorMessage: true, errorTitle: 'T', error: 'E', promptTitle: 'PT', prompt: 'P' });
    sheet.setDataValidations(rules);
    expect(exportDvRules(sheet, (await host()).wb._sheetResolver())).toBeDefined();
  });

  it('cuts the rules a sheet cannot hold, in file order, and leaves out those with a formula over the editor’s bound, and counts each', async () => {
    const { sheet, host: h } = await host();
    const one = (n: number): SpreadsheetDataValidation => ({ ranges: [R(n, 0, n, 0)], type: 'none' });
    expect(importDvRules([one(0), one(1), one(2), one(3)], sheet, h, { rules: 2 })).toMatchObject({ cut: 2, tooLong: 0 });
    expect(importDvRules([{ ranges: [R(0, 0, 0, 0), R(1, 0, 1, 0)], type: 'none' }, one(2), one(3)], sheet, h, { ranges: 2 })).toMatchObject({ cut: 2, rules: [{ id: 'v00001' }] });
    const long = 'x'.repeat(MAX_DV_FORMULA_CHARS + 1);
    const cut = importDvRules([{ ranges: [R(0, 0, 0, 0)], type: 'custom', formula1: long }, { ranges: [R(1, 0, 1, 0)], type: 'whole', operator: 'between', formula1: '1', formula2: long }, one(2)], sheet, h);
    expect(cut).toMatchObject({ cut: 0, tooLong: 2 });
    expect(cut.rules).toHaveLength(1);
    expect(dvCutItem(2, ['A', 'B', 'C', 'D', 'E', 'F'])).toMatchObject({ id: 'xlsx.package.sizeLimit', count: 2, state: 'lost', where: ['A', 'B', 'C', 'D', 'E'] });
    expect(roomDvItem({ count: 3, where: ['S'] })).toMatchObject({ id: 'xlsx.package.sizeLimit', count: 3, state: 'lost', where: ['S'] });
    expect(roomDvItem({ count: 3, where: ['S'] }).effect).toContain(String(MAX_DV_RULES_ROOM));
  });

  it('renames the sheets named by the formulas of the file’s rules', () => {
    const list: SpreadsheetDataValidation[] = [{ ranges: [R(0, 0, 0, 0)], type: 'list', formula1: 'Old!A1:A3' }, { ranges: [R(0, 0, 0, 0)], type: 'none' }, { ranges: [R(0, 0, 0, 0)], type: 'whole', operator: 'between', formula1: '1', formula2: 'Old!B1' }];
    mapDvFormulaTexts(list, (t) => t.replace('Old', 'New'));
    expect(list.map((r) => [r.formula1, r.formula2])).toEqual([['New!A1:A3', undefined], [undefined, undefined], ['1', 'New!B1']]);
  });

  it('exports nothing for a sheet without rules or whose rules all lost their lines, and writes a list typed in with its quotes doubled', async () => {
    const { wb, sheet, host: h } = await host();
    expect(exportDvRules(sheet, wb._sheetResolver())).toBeUndefined();
    const { rules } = importDvRules([{ ranges: [R(1, 1, 1, 1)], type: 'list', formula1: '"say ""hi"",ok"' }], sheet, h);
    sheet.setDataValidations(rules);
    expect(rules[0].items).toEqual(['say "hi"', 'ok']);
    expect((exportDvRules(sheet, wb._sheetResolver()) as SpreadsheetDataValidation[])[0].formula1).toBe(inlineListText(['say "hi"', 'ok']));
    sheet.deleteRows(1, 1);
    expect(exportDvRules(sheet, wb._sheetResolver())).toBeUndefined();
  });

  it('moves a relative formula by the difference when the first range that is left is not at the anchor', async () => {
    const { wb, sheet, host: h } = await host();
    const { rules } = importDvRules([{ ranges: [R(1, 0, 1, 0), R(5, 0, 5, 0)], type: 'custom', formula1: 'A2>0' }], sheet, h);
    sheet.setDataValidations(rules);
    sheet.deleteRows(1, 1);
    const out = exportDvRules(sheet, wb._sheetResolver()) as SpreadsheetDataValidation[];
    // (the first range was deleted: the second is the first now, at row 5 (index 4 after the delete); the formula read A2 for row 2, so it reads its own row)
    expect(out[0].ranges[0]).toEqual(R(4, 0, 4, 0));
    expect(out[0].formula1).toBe('A5>0');
  });
});

describe('the limits of the model and the names of the file', () => {
  it('cuts the rules a sheet cannot hold when a file is opened, in file order, and tells it under xlsx.package.sizeLimit', async () => {
    const list: SpreadsheetDataValidation[] = Array.from({ length: 5003 }, (_, i) => ({ ranges: [R(i, 0, i, 0)], type: 'none' as const }));
    const { wb, loss } = await opened(await fileWith(list));
    expect(sheetOf(wb).getDvRules()).toHaveLength(5000);
    expect(loss.find((i) => i.id === 'xlsx.package.sizeLimit' && /data validation/.test(i.label))).toMatchObject({ count: 3, where: ['S'], state: 'lost' });
  });

  it('writes the name a sheet has in the file into the formulas of the rules (a name over 31 characters is shortened)', async () => {
    const wb = new WorkbookImpl('w', 'W');
    const long = 'A sheet with a name that is over thirty-one characters long';
    wb.addSheet(long);
    wb.setCellValue(wb.getSheetIdByName(long), 0, 0, 'z');
    const sheet = wb.getSheet() as SheetImpl;
    const { rules } = importDvRules(
      [{ ranges: [R(0, 0, 4, 0)], type: 'list', formula1: `'${long}'!$A$1:$A$3` }],
      sheet,
      { parse: (f, r, c) => wb._parseFormula(f, r, c), resolver: wb._sheetResolver(), fromFile: (t) => t }
    );
    sheet.setDataValidations(rules);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m: string) => void warnings.push(m) });
    const xml = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');
    const short = long.slice(0, 31);
    expect(xml).toContain(`<formula1>'${short}'!$A$1:$A$3</formula1>`);
    expect(warnings.some((w) => /is named/.test(w))).toBe(true);
  });
});

describe('a file written with rules', () => {
  it('a rule with a bad range or type is left out by the writer and told through onWarning with the id', async () => {
    const warnings: string[] = [];
    const bytes = await exportXlsx({ sheets: [{ name: 'S', cells: new Map(), dataValidations: [{ ranges: [R(0, 0, 0, 0)], type: 'nope' as never }] }], onWarning: (m: string) => warnings.push(m) } as never);
    expect(warnings).toEqual([expect.stringMatching(/^xlsx\.dv\.dropped: sheet "S": rule 1: .*it was left out\.$/)]);
    expect((await opened(bytes)).wb.getSheet().getDvRules?.()).toEqual([]);
    expect(await fileWith([])).toBeDefined();
  });
});
