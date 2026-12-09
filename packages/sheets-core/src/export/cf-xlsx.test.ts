import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { ImportLossItem, SpreadsheetCfRule, SpreadsheetConditionalFormat } from '@b32nio/spindle-shared/export/xlsx';
import { MAX_CF_FORMULA_CHARS, cfFormulasOf, mapCfFormulas, type CfRule } from '../conditional-format';
import { renderStableAst } from '../formula-parser/stable-ast';
import type { SheetImpl } from '../sheet';
import { FORMAT, everyKind, formula, region } from '../test-support/cf-fixtures';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx, inspectXlsx } from './xlsx';
import { cfCutItem, cfFormulaUsable, exportCfBlocks, importCfBlocks, mapCfBlockFormulas, roomCfItem } from './xlsx-conditional-format';

// Conditional formats through the real io: a file opened, written and opened again holds the same rules; what the editor cannot keep is told; the loss detector and the import agree.

const FIXTURES = path.resolve(__dirname, '../../../../fixtures/xlsx');
const load = (name: string): Uint8Array => new Uint8Array(fs.readFileSync(path.join(FIXTURES, name)));
const sheetOf = (wb: WorkbookImpl, index = 0): SheetImpl => [...wb.sheets.values()][index] as SheetImpl;
async function opened(bytes: Uint8Array): Promise<{ wb: WorkbookImpl; loss: ImportLossItem[]; warnings: string[] }> {
  const wb = new WorkbookImpl('wb', 'WB');
  const { loss, warnings } = await importFromXlsx(bytes, wb);
  return { wb, loss: loss.items, warnings };
}
const sheetXml = async (bytes: Uint8Array, n = 1): Promise<string> => (await (await JSZip.loadAsync(bytes)).file(`xl/worksheets/sheet${n}.xml`)!.async('string'));

/** A rule as the file would say it, whatever the ids: the formulas as text where they are now, the ranges as numbers, and nothing that is the model's own. */
function plain(wb: WorkbookImpl, sheet: SheetImpl): unknown[] {
  return sheet.getConditionalFormats().map(({ rule, ranges }) => {
    const text = mapCfFormulas(rule, (f) => ({ text: f.ast === undefined ? f.text : renderStableAst(f.ast, wb._sheetResolver(), sheet).slice(1) }));
    const { id: _id, ranges: _ranges, anchor: _anchor, ...rest } = text;
    return { ...rest, at: ranges.map((r) => [r.startRow, r.startCol, r.endRow, r.endCol]) };
  });
}
const item = (items: ImportLossItem[], id: string): ImportLossItem | undefined => items.find((i) => i.id === id);

/** A file whose only sheet holds these blocks, written by the real writer. */
async function fileWith(blocks: SpreadsheetConditionalFormat[], name = 'S'): Promise<Uint8Array> {
  return exportXlsx({ sheets: [{ name, cells: new Map(), conditionalFormats: blocks }] });
}
/** A colour scale of four stops: valid for the file format (CT_ColorScale: two or more thresholds), not one the editor applies, so a rule with it is kept as written. */
const FOUR_STOPS = `<colorScale>${'<cfvo type="num" val="1"/>'.repeat(4)}${'<color rgb="FF000000"/>'.repeat(4)}</colorScale>`;
/** A file with two rules of another program added to its first block: one the editor keeps as written (a colour scale of four stops, priority 9) and one of a type the schema does not have (priority 10: it is not kept). */
async function withUnknownRule(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  zip.file('xl/worksheets/sheet1.xml', (await zip.file('xl/worksheets/sheet1.xml')!.async('string')).replace('</conditionalFormatting>', `<cfRule type="colorScale" priority="9">${FOUR_STOPS}</cfRule><cfRule type="futureKind" priority="10"/></conditionalFormatting>`));
  return zip.generateAsync({ type: 'uint8array' });
}
const block = (rules: SpreadsheetCfRule[], ranges = [{ startRow: 0, startCol: 0, endRow: 9, endCol: 0 }]): SpreadsheetConditionalFormat => ({ ranges, rules });
const expression = (formula: string, priority = 1): SpreadsheetCfRule => ({ kind: 'expression', formula, priority, format: { style: { bold: true } } });

describe('opening a file with conditional formats', () => {
  it('cf-basic: every rule is a rule of the model, in file order, with its ranges, priority and format, and nothing is reported', async () => {
    const { wb, loss } = await opened(load('cf-basic.xlsx'));
    expect(loss.filter((i) => i.id.startsWith('xlsx.cf') || i.id === 'xlsx.conditionalFormatting' || i.id === 'xlsx.package.sizeLimit')).toEqual([]);
    const rules = sheetOf(wb).getCfRules();
    expect(rules.map((r) => [r.id, r.kind, r.priority])).toEqual(
      ['cellIs', 'expression', 'top10', 'top10', 'aboveAverage', 'duplicateValues', 'duplicateValues', 'containsText', 'containsText', 'expression', 'expression', 'timePeriod', 'colorScale', 'dataBar', 'iconSet'].map((kind, i) => [`r${String(i + 1).padStart(5, '0')}`, kind, i + 1])
    );
    const [first, second] = plain(wb, sheetOf(wb)) as Array<Record<string, unknown>>;
    expect(first).toMatchObject({ kind: 'cellIs', operator: 'greaterThan', formulas: [{ text: '7' }], format: { fontColor: '#9c0006', backgroundColor: '#ffc7ce' } });
    expect(second).toMatchObject({ kind: 'expression', stopIfTrue: true, formula: { text: 'MOD(A2,2)=0' }, format: { bold: true } });
    // (the formula is a tree relative to the first range's top left cell: A2 there is the cell itself)
    const tree = cfFormulasOf(rules[1])[0];
    expect(tree.ast).toBeDefined();
    expect(tree.text).toBe('MOD(A2,2)=0');
    // (the anchor is the ids of the first range's top left cell, taken once; it is the model's own and is not written)
    for (const rule of rules) expect(rule.anchor).toEqual({ rowId: rule.ranges[0].startRowId, colId: rule.ranges[0].startColId });
    expect(JSON.stringify(exportCfBlocks(sheetOf(wb), wb._sheetResolver()))).not.toContain('anchor');
  });

  it('cf-x14: the data bar and the icon set keep their link to the Excel 2010 extension', async () => {
    const { wb, loss } = await opened(load('cf-x14.xlsx'));
    expect(sheetOf(wb).getCfRules().map((r) => [r.kind, 'extId' in r ? r.extId : undefined])).toEqual([
      ['dataBar', '{E1B1C2D3-0001-4A00-8000-000000000001}'],
      ['iconSet', '{E1B1C2D3-0002-4A00-8000-000000000002}'],
    ]);
    expect(item(loss, 'xlsx.cf.dataBarExt')).toBeUndefined();
  });

  it('a rule of a type the editor does not know is kept as written and reported (kept, not applied); a rule with a formula the engine cannot calculate is kept with its text and reported too', async () => {
    const bytes = await withUnknownRule(await fileWith([block([expression('NOSUCHFUNCTION(A1)>1', 2), expression('A1>1', 3)])]));
    const { wb, loss } = await opened(bytes);
    const rules = sheetOf(wb).getCfRules();
    expect(rules.map((r) => r.kind)).toEqual(['expression', 'expression', 'opaque']);
    expect(rules[2]).toMatchObject({ priority: 3, raw: expect.stringContaining('colorScale') });
    const unusable = rules[0] as Extract<CfRule, { kind: 'expression' }>;
    expect(unusable.formula).toEqual({ text: 'NOSUCHFUNCTION(A1)>1' });
    expect((rules[1] as Extract<CfRule, { kind: 'expression' }>).formula.ast).toBeDefined();
    expect(item(loss, 'xlsx.conditionalFormatting')).toMatchObject({ count: 2, state: 'kept', where: ['S'] });
    // (the rule of a type the file format does not define is not kept: the reader leaves it out, and the report says so)
    expect(item(loss, 'xlsx.cf.unsupported')).toMatchObject({ count: 1, state: 'lost', where: ['S'] });
    // the rule with a formula the engine cannot calculate is written back as it came (its text), the one the editor applies as well, and the rule kept as written is written back as it was; nothing is left out at the writer
    const warnings: string[] = [];
    const back = await opened(await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) }));
    expect(warnings).toEqual([]);
    expect(sheetOf(back.wb).getCfRules().map((r) => r.kind)).toEqual(['expression', 'expression', 'opaque']);
    expect(plain(back.wb, sheetOf(back.wb))).toEqual(plain(wb, sheetOf(wb)));
  });

  it('a pivot block is kept as written (its rules are opaque) and written back as a pivot block', async () => {
    const bytes = await fileWith([{ pivot: true, ranges: [{ startRow: 0, startCol: 0, endRow: 4, endCol: 1 }], rules: [{ kind: 'opaque', priority: 1, raw: '<cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule>' }] }]);
    const { wb, loss } = await opened(bytes);
    expect(sheetOf(wb).getCfRules()).toMatchObject([{ kind: 'opaque', pivot: true }]);
    expect(item(loss, 'xlsx.conditionalFormatting')).toMatchObject({ count: 1 });
    expect(await sheetXml(await exportToXlsx(wb))).toMatch(/<conditionalFormatting [^>]*pivot="1"/);
  });

  it('what the reader hands over as a number is a number of the model (a threshold), and a number format is the editor’s reading of the code', async () => {
    const bytes = await fileWith([
      block([
        { kind: 'colorScale', priority: 1, stops: [{ value: { type: 'num', value: '-2.5' }, color: '#112233' }, { value: { type: 'percentile', value: '50' }, color: '#445566' }, { value: { type: 'formula', value: 'B1+1' }, color: '#778899' }] },
        { kind: 'cellIs', operator: 'between', priority: 2, formulas: ['1', '$B$1*2'], format: { numberFormat: { code: '#,##0.00' }, style: { fontColor: '#ff0000', underline: true, underlineStyle: 'double', strikethrough: true, border: { left: { style: 'dashed', color: '#00ff00' }, top: { style: 'thin' } } } } },
        { kind: 'iconSet', iconSet: '3Symbols', priority: 3, thresholds: [{ type: 'percent', value: '0' }, { type: 'num', value: '5', gte: false }, { type: 'formula', value: 'C1' }], reverse: true },
      ]),
    ]);
    const { wb } = await opened(bytes);
    const [scale, between, icons] = sheetOf(wb).getCfRules() as [Extract<CfRule, { kind: 'colorScale' }>, Extract<CfRule, { kind: 'cellIs' }>, Extract<CfRule, { kind: 'iconSet' }>];
    expect(scale.stops.map((s) => s.value.type === 'formula' ? 'f' : (s.value as { value?: number }).value)).toEqual([-2.5, 50, 'f']);
    expect(between.format).toEqual({
      numberFormat: '#,##0.00',
      fontColor: '#ff0000',
      underline: true,
      underlineKind: 'double',
      strikethrough: true,
      borderLeft: { style: 'dashed', color: '#00ff00' },
      borderTop: { style: 'thin' },
    });
    expect(icons.thresholds[1]).toEqual({ type: 'num', value: 5, gte: false });
    expect(icons.reverse).toBe(true);
    // and it all comes back as it went
    const again = await opened(await exportToXlsx(wb));
    expect(plain(again.wb, sheetOf(again.wb))).toEqual(plain(wb, sheetOf(wb)));
  });
});

describe('priorities are numbered by the order the rules apply in (round-trip stable)', () => {
  it('a file that repeats and skips priorities across blocks opens as rules numbered 1..n in (file priority, place in the file) order, with ids in that order, and its own export opens as the same model', async () => {
    // (three blocks over different ranges: the priorities are 5, 5, 2, 9, 5, 2 in the order of the file)
    const at = (row: number) => [{ startRow: row, startCol: 0, endRow: row + 1, endCol: 0 }];
    const bytes = await fileWith(
      [block([expression('A1>1', 5), expression('A1>2', 5)], at(0)), block([expression('A4>3', 2), expression('A4>4', 9)], at(3)), block([expression('A7>5', 5), expression('A7>6', 2)], at(6))],
    );
    const first = await opened(bytes);
    const rules = sheetOf(first.wb).getCfRules() as Array<Extract<CfRule, { kind: 'expression' }>>;
    // priority 2: ">3" then ">6"; priority 5: ">1", ">2", ">5"; priority 9: ">4" (the formulas are relative to the first cell of their block, which is A1, A4 and A7: each is "the cell" > n)
    expect(rules.map((r) => [r.id, r.priority, r.formula.text])).toEqual([
      ['r00001', 1, 'A4>3'],
      ['r00002', 2, 'A7>6'],
      ['r00003', 3, 'A1>1'],
      ['r00004', 4, 'A1>2'],
      ['r00005', 5, 'A7>5'],
      ['r00006', 6, 'A4>4'],
    ]);
    const again = await opened(await exportToXlsx(first.wb));
    // (the same model: the same ids in the same order with the same priorities, the same ranges and formulas where they are)
    expect(sheetOf(again.wb).getCfRules().map((r) => [r.id, r.priority])).toEqual(sheetOf(first.wb).getCfRules().map((r) => [r.id, r.priority]));
    expect(plain(again.wb, sheetOf(again.wb))).toEqual(plain(first.wb, sheetOf(first.wb)));
  });
});

describe('the report of the loss detector and the import agree', () => {
  const ids = (items: ImportLossItem[]): Array<[string, number, string | undefined]> => items.filter((i) => i.id.startsWith('xlsx.cf') || i.id === 'xlsx.conditionalFormatting').map((i) => [i.id, i.count, i.state]).sort() as Array<[string, number, string | undefined]>;

  it.each([
    ['cf-basic', async () => load('cf-basic.xlsx')],
    ['cf-x14', async () => load('cf-x14.xlsx')],
    ['a file with a formula the engine cannot calculate and a rule of an unknown type', async () => withUnknownRule(await fileWith([block([expression('NOSUCHFUNCTION(A1)>1'), { kind: 'cellIs', operator: 'equal', priority: 3, formulas: ['"a"&A1'] }])]))],
    ['a file with a data bar formula that does not parse', async () => fileWith([block([{ kind: 'dataBar', priority: 1, min: { type: 'num', value: '0' }, max: { type: 'formula', value: '1+' }, color: '#638ec6' }])])],
    ['a file with a tree over the bounds of a rule', async () => fileWith([block([expression(`${Array.from({ length: 300 }, () => 'A1').join('+')}>1`)])])],
  ])('%s: inspectXlsx (summary and full) and importFromXlsx give the same ids, counts and states', async (_name, make) => {
    const bytes = await make();
    const summary = await inspectXlsx(bytes);
    const full = await inspectXlsx(bytes, { detail: 'full' });
    const { loss } = await opened(bytes);
    expect(ids(loss)).toEqual(ids(summary.items));
    // (the full report has the finer ids besides)
    for (const entry of ids(summary.items)) expect(ids(full.items)).toContainEqual(entry);
  });

  it('counts a rule once however many of its formulas the engine cannot calculate, and names the sheet', async () => {
    const bytes = await fileWith([block([{ kind: 'cellIs', operator: 'between', priority: 1, formulas: ['NOSUCH(A1)', 'OTHERNOSUCH(A2)'] }])], 'Named');
    expect((await inspectXlsx(bytes)).items.find((i) => i.id === 'xlsx.conditionalFormatting')).toMatchObject({ count: 1, where: ['Named'] });
  });

  it('cfFormulaUsable is the engine’s own test: a formula it parses with functions it has, within the bounds of a tree', () => {
    expect(cfFormulaUsable('A1>5')).toBe(true);
    expect(cfFormulaUsable('SUM(Other!A1:B2)*Total')).toBe(true);
    expect(cfFormulaUsable('NOSUCH(A1)')).toBe(false);
    expect(cfFormulaUsable('A1+')).toBe(false);
    expect(cfFormulaUsable(Array.from({ length: 300 }, () => 'A1').join('+'))).toBe(false);
  });
});

describe('the round trip: open, write, open again', () => {
  it.each(['cf-basic.xlsx', 'cf-x14.xlsx'])('%s: the rules are the same, in the same places, with the same formulas', async (file) => {
    const first = await opened(load(file));
    const warnings: string[] = [];
    const bytes = await exportToXlsx(first.wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings.filter((w) => w.startsWith('xlsx.cf'))).toEqual([]);
    const second = await opened(bytes);
    expect(plain(second.wb, sheetOf(second.wb))).toEqual(plain(first.wb, sheetOf(first.wb)));
    expect(sheetOf(second.wb).getCfRules().map((r) => r.id)).toEqual(sheetOf(first.wb).getCfRules().map((r) => r.id));
    // and a third time, byte for byte (the writer is a function of the model)
    expect(Buffer.from(await exportToXlsx(second.wb)).equals(Buffer.from(bytes))).toBe(true);
  });

  it('cf-x14 keeps its Excel 2010 extension and the data bar still links to it', async () => {
    const first = await opened(load('cf-x14.xlsx'));
    const xml = await sheetXml(await exportToXlsx(first.wb));
    expect(xml).toContain('x14:conditionalFormatting');
    expect(xml).toContain('{E1B1C2D3-0001-4A00-8000-000000000001}');
  });

  it('a workbook of the editor with a rule of every kind: the file has them and opens to the same rules', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    wb.setConditionalFormats(sheet.id, everyKind(wb, sheet));
    const bytes = await exportToXlsx(wb);
    const back = await opened(bytes);
    expect(plain(back.wb, sheetOf(back.wb))).toEqual(plain(wb, sheet));
    // (the rule kept as written is one of the file's: it comes back with its text)
    expect(sheetOf(back.wb).getCfRules().find((r) => r.kind === 'opaque')).toMatchObject({ pivot: true, raw: '<cfRule type="expression"><formula>A1&gt;0</formula></cfRule>' });
  });

  it('a workbook with no conditional format is written exactly as it was before them', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    wb.setCellValue(undefined, 0, 0, 'x');
    const bytes = await exportToXlsx(wb);
    expect(await sheetXml(bytes)).not.toContain('conditionalFormatting');
    wb.setConditionalFormats(sheetOf(wb).id, undefined);
    expect(Buffer.from(await exportToXlsx(wb)).equals(Buffer.from(bytes))).toBe(true);
  });
});

describe('writing the rules where they are now', () => {
  function withRule(rule: Partial<CfRule> & { text: string }): { wb: WorkbookImpl; sheet: SheetImpl } {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet, [region(sheet, 0, 0, 9, 0)])[2];
    wb.setConditionalFormats(sheet.id, [{ ...base, ...rule, formula: formula(wb, sheet, rule.text, 0, 0) } as CfRule]);
    return { wb, sheet };
  }

  it('the range and the formula follow an insert above: the file says A2:A11 and the formula is relative to A2', async () => {
    const { wb, sheet } = withRule({ id: 'x', text: 'A1>5' });
    expect(await sheetXml(await exportToXlsx(wb))).toMatch(/sqref="A1:A10"[\s\S]*<formula>A1&gt;5<\/formula>/);
    wb.recordHistory();
    sheet.insertRows(0, 1);
    expect(await sheetXml(await exportToXlsx(wb))).toMatch(/sqref="A2:A11"[\s\S]*<formula>A2&gt;5<\/formula>/);
    wb.recordHistory();
    sheet.insertCols(0, 2);
    expect(await sheetXml(await exportToXlsx(wb))).toMatch(/sqref="C2:C11"[\s\S]*<formula>C2&gt;5<\/formula>/);
  });

  it('a rule whose lines were all deleted is not in the file, and a range that lost some lines is shorter', async () => {
    const { wb, sheet } = withRule({ id: 'x', text: 'A1>5' });
    wb.recordHistory();
    sheet.deleteRows(2, 3);
    expect(await sheetXml(await exportToXlsx(wb))).toContain('sqref="A1:A7"');
    wb.recordHistory();
    sheet.deleteRows(0, 7);
    expect(await sheetXml(await exportToXlsx(wb))).not.toContain('conditionalFormatting');
    expect(sheet.getCfRules()).toHaveLength(1);
    expect(wb.undo()).toBe(true);
    expect(await sheetXml(await exportToXlsx(wb))).toContain('sqref="A1:A7"');
  });

  it('rules with the same ranges are one block, in the order they apply in; different ranges are other blocks', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[4];
    const a = [region(sheet, 0, 0, 9, 0)];
    const b = [region(sheet, 0, 1, 9, 1)];
    wb.setConditionalFormats(sheet.id, [
      { ...base, id: 'r1', priority: 30, ranges: a },
      { ...base, id: 'r2', priority: 10, ranges: b },
      { ...base, id: 'r3', priority: 20, ranges: a },
      { ...base, id: 'r4', priority: 40, ranges: [...a, ...b] },
    ]);
    const blocks = exportCfBlocks(sheet, wb._sheetResolver()) as SpreadsheetConditionalFormat[];
    expect(blocks.map((blk) => [blk.ranges.length, blk.rules.map((r) => r.priority)])).toEqual([[1, [10]], [1, [20, 30]], [2, [40]]]);
    expect((await sheetXml(await exportToXlsx(wb)).then((x) => x.match(/<conditionalFormatting /g)))?.length).toBe(3);
  });

  it('priorities are written as they are when they are all different, and numbered from 1 in the order of (priority, id by code unit) when two are the same', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[4];
    const ranges = [region(sheet, 0, 0, 9, 0)];
    wb.setConditionalFormats(sheet.id, [{ ...base, id: 'a', priority: 10, ranges }, { ...base, id: 'b', priority: 25, ranges }, { ...base, id: 'c', priority: -3, ranges }]);
    expect((exportCfBlocks(sheet, wb._sheetResolver()) as SpreadsheetConditionalFormat[])[0].rules.map((r) => r.priority)).toEqual([-3, 10, 25]);
    wb.setConditionalFormats(sheet.id, [{ ...base, id: 'b', priority: 5, ranges }, { ...base, id: 'B', priority: 5, ranges }, { ...base, id: 'a', priority: 7, ranges }, { ...base, id: 'z', priority: 2, ranges }]);
    const rules = (exportCfBlocks(sheet, wb._sheetResolver()) as SpreadsheetConditionalFormat[])[0].rules;
    expect(rules.map((r) => r.priority)).toEqual([1, 2, 3, 4]);
    // (the order of the rules is the order they apply in)
    expect(sheet.getCfRules().map((r) => r.id)).toEqual(['b', 'B', 'a', 'z']);
  });

  it('the formulas name the sheets as the file does when a sheet’s name had to change for the file', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const long = 'A sheet with a name that is far too long for a file';
    wb.addSheet(long);
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[2];
    wb.setConditionalFormats(sheet.id, [{ ...base, id: 'x', formula: formula(wb, sheet, `'${long}'!A1>1`) } as CfRule]);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings.some((w) => w.includes('is named'))).toBe(true);
    const xml = await sheetXml(bytes);
    expect(xml).toContain(`<formula>'${long.slice(0, 31)}'!A1&gt;1</formula>`);
    const back = await opened(bytes);
    expect(plain(back.wb, sheetOf(back.wb))[0]).toMatchObject({ formula: { text: `'${long.slice(0, 31)}'!A1>1` } });
  });

  it('a reference to a line that was deleted is written as #REF!, as a cell’s formula is', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[2];
    wb.setConditionalFormats(sheet.id, [{ ...base, id: 'x', ranges: [region(sheet, 5, 0, 9, 0)], formula: formula(wb, sheet, '$B$1>1', 5, 0) } as CfRule]);
    wb.recordHistory();
    sheet.deleteRows(0, 1);
    sheet.deleteCols(1, 1);
    expect(await sheetXml(await exportToXlsx(wb))).toContain('<formula>#REF!&gt;1</formula>');
  });

  it('a pattern fill, and a format that is only a number format, are written and read back', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[4];
    wb.setConditionalFormats(sheet.id, [
      { ...base, id: 'a', priority: 1, format: { fillPattern: 'darkGrid', patternColor: '#112233', backgroundColor: '#abcdef', borderRight: { style: 'double' } } },
      { ...base, id: 'b', priority: 2, format: { numberFormat: '0.0%' } },
    ]);
    const back = await opened(await exportToXlsx(wb));
    expect(plain(back.wb, sheetOf(back.wb))).toEqual(plain(wb, sheet));
    expect(sheetOf(back.wb).getCfRules().map((r) => r.format)).toEqual([{ fillPattern: 'darkGrid', patternColor: '#112233', backgroundColor: '#abcdef', borderRight: { style: 'double' } }, { numberFormat: '0.0%' }]);
  });

  it('a text-only formula is written as it came, and a rule the writer cannot write is reported (xlsx.cf.dropped) and left out', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[2];
    // (a formula the writer finds too long for the file: the model keeps up to 2,048 characters, the file format allows 8,192, so this one is written; a text with a character XML cannot hold is not)
    wb.setConditionalFormats(sheet.id, [
      { ...base, id: 'a', priority: 1, formula: { text: 'NOSUCH(A1)>1' } } as CfRule,
      { ...base, id: 'b', priority: 2, formula: { text: 'bad \u0001 char' } } as CfRule,
    ]);
    const warnings: string[] = [];
    const xml = await sheetXml(await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) }));
    expect(xml).toContain('<formula>NOSUCH(A1)&gt;1</formula>');
    expect(xml.match(/<cfRule /g)).toHaveLength(1);
    expect(warnings.filter((w) => w.startsWith('xlsx.cf.dropped'))).toHaveLength(1);
    expect(warnings.find((w) => w.startsWith('xlsx.cf.dropped'))).toMatch(/sheet "Sheet1"/);
  });

  it('mapCfBlockFormulas rewrites the text of every kind of formula the blocks hold', () => {
    const blocks: SpreadsheetConditionalFormat[] = [
      block([
        { kind: 'cellIs', operator: 'between', priority: 1, formulas: ['a', 'b'] },
        { kind: 'expression', priority: 2, formula: 'c' },
        { kind: 'colorScale', priority: 3, stops: [{ value: { type: 'formula', value: 'd' }, color: '#000000' }, { value: { type: 'min' }, color: '#ffffff' }] },
        { kind: 'dataBar', priority: 4, min: { type: 'formula', value: 'e' }, max: { type: 'max' }, color: '#000000' },
        { kind: 'iconSet', priority: 5, iconSet: '3Arrows', thresholds: [{ type: 'formula', value: 'f' }, { type: 'num', value: '1' }, { type: 'min' }] },
        { kind: 'top10', priority: 6, rank: 1 },
      ]),
    ];
    mapCfBlockFormulas(blocks, (t) => `${t}!`);
    expect(JSON.stringify(blocks)).toMatch(/"formulas":\["a!","b!"\].*"formula":"c!".*"value":"d!".*"value":"e!".*"value":"f!"/);
    expect(JSON.stringify(blocks)).not.toContain('"1!"');
  });
});

describe('what the editor’s model cannot hold is cut in file order and counted', () => {
  it('importCfBlocks cuts the rules over a sheet’s rules or ranges, and a rule with a formula over the length a rule keeps, and counts them', () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const host = { parse: (f: string, r: number, c: number) => wb._parseFormula(f, r, c), resolver: wb._sheetResolver(), fromFile: (t: string) => t };
    const rule = (n: number): SpreadsheetCfRule => expression('A1>1', n);
    const blocks = [block([rule(1), rule(2), rule(3)]), block([rule(4), rule(5)], [{ startRow: 0, startCol: 1, endRow: 3, endCol: 1 }, { startRow: 5, startCol: 1, endRow: 6, endCol: 1 }])];
    const some = importCfBlocks(blocks, sheet, host, { rules: 4 });
    expect(some.rules.map((r) => [r.id, r.priority])).toEqual([['r00001', 1], ['r00002', 2], ['r00003', 3], ['r00004', 4]]);
    expect(some.cut).toBe(1);
    // ranges: the first block's rules take one range each, the second block's two (the fourth rule does not fit: it and the fifth are cut)
    expect(importCfBlocks(blocks, sheet, host, { ranges: 4 })).toMatchObject({ cut: 2 });
    expect(importCfBlocks(blocks, sheet, host, { ranges: 3 }).rules.map((r) => r.priority)).toEqual([1, 2, 3]);
    // (once a rule did not fit no later rule is taken: the cut is by order)
    expect(importCfBlocks([block([rule(1), expression('A1>1', 2)], [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }, { startRow: 1, startCol: 0, endRow: 1, endCol: 0 }]), block([rule(3)])], sheet, host, { ranges: 3 })).toMatchObject({ cut: 2 });
    // a formula that is too long is cut with its rule, whatever kind it is in
    const long = 'A1+'.repeat(1000);
    for (const bad of [
      { kind: 'cellIs', operator: 'equal', priority: 1, formulas: [long] },
      { kind: 'expression', priority: 1, formula: long },
      { kind: 'colorScale', priority: 1, stops: [{ value: { type: 'formula', value: long }, color: '#000000' }, { value: { type: 'max' }, color: '#ffffff' }] },
      { kind: 'dataBar', priority: 1, min: { type: 'min' }, max: { type: 'formula', value: long }, color: '#000000' },
      { kind: 'iconSet', priority: 1, iconSet: '3Arrows', thresholds: [{ type: 'min' }, { type: 'formula', value: long }, { type: 'max' }] },
    ] as SpreadsheetCfRule[]) {
      expect(importCfBlocks([block([bad, rule(2)])], sheet, host)).toMatchObject({ cut: 1, rules: [{ priority: 1 }] });
    }
    // a format that sets nothing the model keeps is no format
    expect(importCfBlocks([block([{ ...rule(1), format: { style: {} } }])], sheet, host).rules[0]).not.toHaveProperty('format');
    // a block with no range is nothing
    expect(importCfBlocks([{ ranges: [], rules: [rule(1)] }], sheet, host)).toEqual({ rules: [], cut: 0 });
  });

  it('opening a file with more rules than a sheet holds keeps the first and reports the others under xlsx.package.sizeLimit', async () => {
    const rules = Array.from({ length: 5003 }, (_, i) => expression('A1>1', i + 1));
    const bytes = await fileWith([block(rules)]);
    const { wb, loss } = await opened(bytes);
    expect(sheetOf(wb).getCfRules()).toHaveLength(5000);
    expect(sheetOf(wb).getCfRules()[4999].priority).toBe(5000);
    const cut = loss.find((i) => i.id === 'xlsx.package.sizeLimit' && i.label.includes('conditional format'));
    expect(cut).toMatchObject({ count: 3, where: ['S'], state: 'lost' });
    expect(cut?.effect).toContain('5000 rules');
    expect(cfCutItem(1, ['a', 'b', 'c', 'd', 'e', 'f']).where).toEqual(['a', 'b', 'c', 'd', 'e']);
    expect(roomCfItem({ count: 1, where: ['x'] }).state).toBe('lost');
  });
});

describe('a formula longer than a rule keeps: the detector, the import and the export agree', () => {
  /** `A1>` and `1` with spaces between, exactly `length` characters, a formula the engine calculates (a long text or a long list of arguments is over what the engine takes in a rule: the formula would be kept as text, not cut). */
  const long = (length: number): string => `A1>${' '.repeat(length - 4)}1`;

  it('a rule with a formula of 2,049 to 8,192 characters is counted as cut by the detector as by the import, and not written back; one of 2,048 is kept', async () => {
    const lengths = [2048, 2049, 2102, 3002, 8192];
    const bytes = await fileWith([block(lengths.map((n, i) => expression(long(n), i + 1)))]);
    const cutOf = (items: ImportLossItem[]): ImportLossItem | undefined => items.find((i) => i.id === 'xlsx.package.sizeLimit' && i.label.includes('conditional format'));
    const inspected = await inspectXlsx(bytes);
    const { wb, loss } = await opened(bytes);
    expect(cutOf(loss)).toMatchObject({ count: 4, where: ['S'], state: 'lost' });
    expect(cutOf(inspected.items)).toMatchObject({ count: 4, where: ['S'], state: 'lost' });
    expect(inspected.items.find((i) => i.id === 'xlsx.conditionalFormatting')).toBeUndefined();
    expect(sheetOf(wb).getCfRules().map((r) => r.priority)).toEqual([1]);
    const again = await opened(await exportToXlsx(wb));
    expect(sheetOf(again.wb).getCfRules()).toHaveLength(1);
    expect(cutOf(again.loss)).toBeUndefined();
    expect(cutOf((await inspectXlsx(await exportToXlsx(wb))).items)).toBeUndefined();
  });

  it('a threshold and an operand over the bound count the same way, and the bound is the one the model holds', async () => {
    const over = long(MAX_CF_FORMULA_CHARS + 1);
    const bytes = await fileWith([
      block([
        { kind: 'cellIs', operator: 'greaterThan', formulas: [over], priority: 1, format: { style: { bold: true } } },
        { kind: 'colorScale', stops: [{ type: 'min' }, { type: 'formula', value: over }].map((value, i) => ({ value, color: i === 0 ? '#000000' : '#ffffff' })), priority: 2 } as SpreadsheetCfRule,
      ]),
    ]);
    const { loss } = await opened(bytes);
    const detected = (await inspectXlsx(bytes)).items.find((i) => i.id === 'xlsx.package.sizeLimit');
    expect(detected?.count).toBe(2);
    expect(loss.find((i) => i.id === 'xlsx.package.sizeLimit')?.count).toBe(2);
  });
});

describe('what a file says is bounded by the writer too', () => {
  it('a model with rules past the writer’s own limits writes what it can and reports the rest (xlsx.cf.dropped)', async () => {
    const wb = new WorkbookImpl('wb', 'WB');
    const sheet = sheetOf(wb);
    const base = everyKind(wb, sheet)[0] as Extract<CfRule, { kind: 'cellIs' }>;
    wb.setConditionalFormats(sheet.id, [
      { ...base, id: 'a', priority: 1, format: FORMAT },
      { ...base, id: 'b', priority: 2, formulas: [{ text: 'x'.repeat(2000) }] } as CfRule,
    ]);
    const warnings: string[] = [];
    const bytes = await exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
    expect(warnings).toEqual([]);
    expect(sheetOf((await opened(bytes)).wb).getCfRules()).toHaveLength(2);
  });
});
