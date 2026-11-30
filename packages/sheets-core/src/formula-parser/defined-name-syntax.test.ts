import { FormulaParser } from './parser';
import { cloneStableAst, deleteSheetRefsInAst, renameSheetsInAst, renderStableAst, toStableAst, type StableFormulaNode } from './stable-ast';
import { WorkbookImpl } from '../workbook';

const parser = new FormulaParser();
const parse = (formula: string) => parser.parse(formula);

describe('a defined name in a formula', () => {
  it('is a variable node, with the sheet it is written with', () => {
    expect(parse('Total+1').ast).toMatchObject({ type: 'operator', left: { type: 'variable', value: 'Total' } });
    expect(parse('Sheet1!Total').ast).toEqual({ type: 'variable', value: 'Total', scope: 'Sheet1' });
    expect(parse("'My Sheet'!Total_2").ast).toEqual({ type: 'variable', value: 'Total_2', scope: 'My Sheet' });
    expect(parse('SUM(Data!Rates)').ast).toMatchObject({ type: 'function', args: [{ type: 'variable', value: 'Rates', scope: 'Data' }] });
    expect(parse('Data!Total.Net').ast).toMatchObject({ type: 'variable', value: 'Total.Net', scope: 'Data' });
    expect(parse('A1:Total').ast).toMatchObject({ type: 'operator', operator: ':' }); // a range operator over a cell and a name
  });

  it('a name written with a sheet before a call, a 3D sheet span or a number is an error, as before', () => {
    expect(parse('Sheet1!SUM(1)').error).toBeDefined();
    expect(parse('Sheet1:Sheet3!Total').error).toBeDefined();
    expect(parse('Sheet1!').error).toBeDefined();
    expect(parse('Sheet1!+').error).toBeDefined();
  });

  it('prints with its sheet, and follows a rename of the sheet', () => {
    const wb = new WorkbookImpl('w', 'W');
    const sheet = wb.getSheet();
    const resolver = { getSheet: () => sheet };
    const ast = toStableAst(parse('Sheet1!Total+Total').ast, resolver, sheet, 0, 0);
    expect(renderStableAst(ast, resolver, sheet)).toBe('=Sheet1!Total+Total');
    renameSheetsInAst(ast, new Map([['SHEET1', 'My Sheet']]));
    expect(renderStableAst(ast, resolver, sheet)).toBe("='My Sheet'!Total+Total");
  });
});

describe('cloneStableAst and deleteSheetRefsInAst', () => {
  const wb = new WorkbookImpl('w', 'W');
  const first = wb.getSheet();
  const second = wb.getSheet(wb.addSheet('Gone').id);
  const resolver = { getSheet: (name?: string) => (name === 'Gone' ? second : first) };
  const ast = (text: string) => toStableAst(parse(text).ast, resolver, first, 0, 0);
  const render = (node: StableFormulaNode) => renderStableAst(node, resolver, first);

  it('a clone shares nothing with the original, array constants included', () => {
    const original = ast('SUM(Sheet1!A1:B2,{1,2;3,4})+Gone!A1+Total');
    const copy = cloneStableAst(original);
    expect(copy).toEqual(original);
    expect(copy).not.toBe(original);
    renameSheetsInAst(copy, new Map([['GONE', 'Elsewhere']]));
    expect(JSON.stringify(original)).toContain('"Gone"');
    expect(JSON.stringify(copy)).not.toContain('"Gone"');
    const arrayNode = ast('{1,2;3,4}');
    const clonedArray = cloneStableAst(arrayNode);
    expect(clonedArray).toEqual(arrayNode);
    expect((clonedArray.value as unknown[][])[0]).not.toBe((arrayNode.value as unknown[][])[0]);
  });

  it('turns every reference to the sheet into #REF!, in every kind of node, and leaves the original alone', () => {
    const original = ast('Gone!A1+SUM(Gone!B1:C2,Sheet1!A1)+Gone!A:A+Gone!Total+Sheet1!Total+Total+@Gone!A1+Gone!A1%');
    const text = render(original);
    const after = deleteSheetRefsInAst(original, 'gone');
    expect(render(after)).toBe('=#REF!+SUM(#REF!,Sheet1!A1)+#REF!+#REF!+Sheet1!Total+Total+@#REF!+#REF!%');
    expect(render(original)).toBe(text);
    // a 3D span that still has the sheet at an end
    const span: StableFormulaNode = { ...ast('Sheet1:Gone!A1'), type: 'ref3d', sheetEnd: 'Gone' };
    expect(deleteSheetRefsInAst(span, 'GONE')).toEqual({ type: 'error', value: '#REF!' });
    expect(deleteSheetRefsInAst(ast('1+2'), 'Gone')).toEqual(ast('1+2'));
  });
});
