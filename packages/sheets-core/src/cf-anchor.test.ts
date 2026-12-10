import { SortManager } from './features/sort';
import { renderStableAst, toStableAst, type StableFormulaNode } from './formula-parser/stable-ast';
import { cfFormulasOf, cfCornerIds, moveAstRowIds, moveCfRowIds, resolveCfAnchor, retargetAstCellsForDelete, sanitizeCfRule, type CfRule } from './conditional-format';
import { exportCfBlocks } from './export/xlsx-conditional-format';
import type { SheetImpl } from './sheet';
import { BOLD, CfFixture, isBold } from './test-support/cf-eval-support';
import { region } from './test-support/cf-fixtures';

// The anchor of a rule (S17, WP5): the cell its formulas are relative to is held as the ids of its row and column, taken once at the import, so what a formula means does not depend on which range is first now. A sort
// moves the row ids inside the formulas of the rules that read the rows (as it moves the ids of the corners), a delete of the line a relative reference is on moves the reference to the line that takes its place.

const sortedBy = (fx: CfFixture, column: number, startRow: number, endRow: number): void => SortManager.sortRows(fx.sheet, [{ column, direction: 'asc' }], { startRow, endRow });
const textOf = (fx: CfFixture, rule: CfRule): string[] => cfFormulasOf(rule).map((f) => renderStableAst(f.ast as StableFormulaNode, fx.wb._sheetResolver(), fx.sheet));

describe('a sort keeps the rules with the places they were written for', () => {
  it('a rule with a relative reference ($B2>4 over A2:A6): the cells that were sorted are formatted by the value that is there now', () => {
    const fx = new CfFixture();
    fx.put(0, [null, 9, 5, 7, 1, 3]).put(1, [null, 9, 5, 7, 1, 3]);
    fx.add((f) => ({ kind: 'expression', formula: f('$B2>4') }), { ranges: [[1, 0, 5, 0]], format: BOLD }).apply();
    expect(fx.rowsWhere(7, isBold)).toEqual([1, 2, 3]);
    sortedBy(fx, 0, 1, 5);
    expect([1, 2, 3, 4, 5].map((r) => fx.sheet.getCell(r, 0)?.value)).toEqual([1, 3, 5, 7, 9]);
    // (bold stays on 5, 7 and 9: the rows 4 to 6)
    expect(fx.rowsWhere(7, isBold)).toEqual([3, 4, 5]);
    expect(textOf(fx, fx.sheet.getCfRules()[0])).toEqual(['=$B2>4']);
    // (a second sort back, descending, again by the value there)
    SortManager.sortRows(fx.sheet, [{ column: 0, direction: 'desc' }], { startRow: 1, endRow: 5 });
    expect(fx.rowsWhere(7, isBold)).toEqual([1, 2, 3]);
  });

  it('a rule on another sheet that reads the rows that were sorted follows them too (ids are unique over the workbook)', () => {
    const fx = new CfFixture();
    const other = fx.wb.addSheet('Other') as SheetImpl;
    fx.put(0, [null, 9, 5, 7, 1, 3]);
    // the formula of a rule of `Other` names a cell of the first sheet: A3>4 (the row that holds 5)
    const text = `${fx.sheet.name}!A3>4`;
    const parsed = fx.wb._parseFormula(`=${text}`, 0, 0);
    expect(parsed.error).toBeFalsy();
    const ast = toStableAst(parsed.ast, fx.wb._sheetResolver(), other, 0, 0);
    fx.wb.setConditionalFormats(other.id, [{ kind: 'expression', id: 'r00001', priority: 1, ranges: [region(other, 0, 0, 0, 0)], formula: { text, ast }, format: BOLD } as CfRule]);
    const before = other.getCfRules()[0];
    const rendered = (rule: CfRule): string => renderStableAst(cfFormulasOf(rule)[0].ast as StableFormulaNode, fx.wb._sheetResolver(), other);
    expect(rendered(before)).toBe(`=${text}`);
    sortedBy(fx, 0, 1, 5);
    // (the reference named A3, a place: the ids at that place are the ones now there, so it still reads A3, and the rule is a new object)
    const after = other.getCfRules()[0];
    expect(rendered(after)).toBe(`=${text}`);
    expect(after).not.toBe(before);
    expect(cfFormulasOf(after)[0].ast).not.toEqual(cfFormulasOf(before)[0].ast);
  });

  it('the anchor of a rule is a place too: its row id is the id now at that place', () => {
    const fx = new CfFixture();
    fx.put(0, [null, 9, 5, 7]);
    fx.add((f) => ({ kind: 'expression', formula: f('A2>4') }), { ranges: [[1, 0, 3, 0]], format: BOLD }).apply();
    const [rule] = fx.sheet.getCfRules();
    expect(fx.sheet.getRowIndex((rule.anchor as { rowId: string }).rowId)).toBe(1);
    sortedBy(fx, 0, 1, 3);
    const [sorted] = fx.sheet.getCfRules();
    expect(fx.sheet.getRowIndex((sorted.anchor as { rowId: string }).rowId)).toBe(1);
    expect(fx.sheet.getConditionalFormats()[0].anchor).toEqual({ row: 1, col: 0 });
  });
});

describe('a delete of the line a relative reference is on', () => {
  it('the row of the anchor and of the reference ($B5>6 over A5:A10, row 5 deleted): the rule goes on over the rows that are left, each reads its own B', () => {
    const fx = new CfFixture();
    fx.put(1, [null, null, null, null, 5, 7, 3, 9, 2, 8]);
    fx.add((f) => ({ kind: 'expression', formula: f('$B5>6') }), { ranges: [[4, 0, 9, 0]], format: BOLD }).apply();
    expect(fx.rowsWhere(10, isBold)).toEqual([5, 7, 9]);
    fx.sheet.deleteRows(4, 1);
    expect(fx.sheet.getConditionalFormats()[0].ranges).toEqual([{ startRow: 4, startCol: 0, endRow: 8, endCol: 0 }]);
    expect(fx.sheet.getConditionalFormats()[0].anchor).toEqual({ row: 4, col: 0 });
    expect(fx.rowsWhere(10, isBold)).toEqual([4, 6, 8]);
    expect(textOf(fx, fx.sheet.getCfRules()[0])).toEqual(['=$B5>6']);
  });

  it('the same for a column (C1>5 over A1:A2, column C deleted): the reference moves to the column that takes its place', () => {
    const fx = new CfFixture();
    fx.put(2, [3, 8]).put(3, [9, 1]);
    fx.add((f) => ({ kind: 'expression', formula: f('C1>5') }), { ranges: [[0, 0, 1, 0]], format: BOLD }).apply();
    expect(fx.rowsWhere(2, isBold)).toEqual([1]);
    fx.sheet.deleteCols(2, 1);
    // (column D is column C now: its values are what the rule reads)
    expect(fx.rowsWhere(2, isBold)).toEqual([0]);
    expect(textOf(fx, fx.sheet.getCfRules()[0])).toEqual(['=C1>5']);
  });

  it('an absolute reference to a deleted line is #REF! (the rule is not applied), and one at the end of the sheet moves to the line before', () => {
    const fx = new CfFixture();
    fx.put(1, [8, 3]);
    fx.add((f) => ({ kind: 'expression', formula: f('$B$1>5') }), { ranges: [[0, 0, 1, 0]], format: BOLD }).apply();
    expect(fx.rowsWhere(2, isBold)).toEqual([0, 1]);
    fx.sheet.deleteRows(0, 1);
    expect(fx.rowsWhere(2, isBold)).toEqual([]);
  });
});

describe('the first range that is left is not the anchor', () => {
  it('ranges A1:A5 and D1:D5 with B1>0: the anchor stays at A1 (or where it went) when the first range loses its rows, and the written formula is relative to the first range that is left', () => {
    const fx = new CfFixture();
    fx.put(1, [1, 0, 1, 0, 1]);
    fx.put(4, [1, 0, 1, 0, 1]);
    fx.add((f) => ({ kind: 'expression', formula: f('B1>0') }), { ranges: [[0, 0, 4, 0], [0, 3, 4, 3]], format: BOLD }).apply();
    expect(fx.rowsWhere(5, isBold, 0)).toEqual([0, 2, 4]);
    expect(fx.rowsWhere(5, isBold, 3)).toEqual([0, 2, 4]);
    const written = (): unknown => exportCfBlocks(fx.sheet, fx.wb._sheetResolver())?.[0];
    expect(JSON.stringify(written())).toContain('"formula":"B1>0"');
    // (the first range's columns are deleted: A is the anchor's, so the anchor goes to the heir, the column after it; the range D1:D5 is now C1:C5 and is the first range)
    fx.sheet.deleteCols(0, 1);
    const [resolved] = fx.sheet.getConditionalFormats();
    expect(resolved.ranges).toEqual([{ startRow: 0, startCol: 2, endRow: 4, endCol: 2 }]);
    expect(resolved.anchor).toEqual({ row: 0, col: 0 });
    // (the file's formula is relative to the first range that is left, C1; the reference was to B1, the column after the anchor's, and the anchor's column is gone, so the reference is the anchor's heir like the anchor is: it reads
    // the cell it is on, C1; that is the one change of meaning a delete of the anchor's own line makes, and it is documented)
    expect(JSON.stringify(written())).toContain('"formula":"C1>0"');
  });
});

describe('resolving the anchor', () => {
  const places = (rows: Record<string, number>, cols: Record<string, number>, heirs?: Parameters<typeof resolveCfAnchor>[1]['keptHeirs']) => ({ getRowIndex: (id: string) => rows[id], getColIndex: (id: string) => cols[id], keptHeirs: heirs });
  const ranges = [{ startRow: 7, startCol: 8, endRow: 9, endCol: 9 }];

  it('is the ids where they are now, the first range\'s top left when the rule has none or a line is nowhere, nothing without a range', () => {
    expect(resolveCfAnchor({ anchor: { rowId: 'r', colId: 'c' } }, places({ r: 2 }, { c: 3 }), ranges)).toEqual({ row: 2, col: 3 });
    expect(resolveCfAnchor({}, places({}, {}), ranges)).toEqual({ row: 7, col: 8 });
    expect(resolveCfAnchor({ anchor: { rowId: 'r', colId: 'c' } }, places({ r: 2 }, {}), ranges)).toEqual({ row: 7, col: 8 });
    expect(resolveCfAnchor({ anchor: { rowId: 'r', colId: 'c' } }, places({}, { c: 3 }), ranges)).toEqual({ row: 7, col: 8 });
    expect(resolveCfAnchor({}, places({}, {}), [])).toBeUndefined();
  });

  it('a deleted line is the first of its heirs that stays', () => {
    const heirs = new Map([['r:r', { a: ['next'] }], ['c:c', { a: ['right'] }]]) as never;
    expect(resolveCfAnchor({ anchor: { rowId: 'r', colId: 'c' } }, places({ next: 4 }, { right: 6 }, heirs), ranges)).toEqual({ row: 4, col: 6 });
  });
});

describe('the anchor in the model', () => {
  const rule = (extra: object = {}): unknown => ({ kind: 'duplicateValues', id: 'a', priority: 1, ranges: [{ startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c2' }], ...extra });

  it('is rebuilt from a peer\'s value: two valid line ids, copied; anything else leaves the rule with no anchor, not without the rule', () => {
    const good = sanitizeCfRule(rule({ anchor: { rowId: 'r1', colId: 'c1', extra: 1 } }));
    expect(good?.anchor).toEqual({ rowId: 'r1', colId: 'c1' });
    for (const anchor of [{ rowId: 'r1' }, { rowId: 'r1', colId: 5 }, { rowId: '__proto__', colId: 'c' }, { rowId: 'r', colId: 'constructor' }, { rowId: '', colId: 'c' }, 'x', 5, null, [], { rowId: 'r'.repeat(200), colId: 'c' }]) {
      const clean = sanitizeCfRule(rule({ anchor }));
      expect(clean).toBeDefined();
      expect(clean?.anchor).toBeUndefined();
    }
    expect(sanitizeCfRule(rule({ anchor: JSON.parse('{"rowId":"r","colId":"c","__proto__":{"x":1}}') }))?.anchor).toEqual({ rowId: 'r', colId: 'c' });
    expect(Object.prototype.hasOwnProperty.call(sanitizeCfRule(rule()) as object, 'anchor')).toBe(false);
  });

  it('is a corner that needs heirs on its axis, and a sort puts its row id at its place', () => {
    const r = sanitizeCfRule(rule({ anchor: { rowId: 'ra', colId: 'ca' } })) as CfRule;
    const rows = new Set<string>();
    const cols = new Set<string>();
    cfCornerIds([r], 'row', rows);
    cfCornerIds([r], 'col', cols);
    expect([...rows].sort()).toEqual(['r1', 'r2', 'ra']);
    expect([...cols].sort()).toEqual(['c1', 'c2', 'ca']);
    const moved = moveCfRowIds([r], new Map([['ra', 'rb']])) as CfRule[];
    expect(moved[0].anchor).toEqual({ rowId: 'rb', colId: 'ca' });
    expect(moved[0].ranges).toEqual(r.ranges);
    expect(moveCfRowIds([r], new Map([['nothing', 'x']]))[0]).toBe(r);
  });
});

describe('the references inside a tree', () => {
  const cell = (rowId: string, colId = 'c', extra: object = {}): StableFormulaNode => ({ type: 'cell', cellRef: { rowId, colId, rowAbsolute: false, colAbsolute: false, ...extra } });
  const range = (a: string, b: string): StableFormulaNode => ({ type: 'range', rangeRef: { start: { rowId: a, colId: 'c', rowAbsolute: false, colAbsolute: false }, end: { rowId: b, colId: 'c', rowAbsolute: false, colAbsolute: false } } });

  it('moveAstRowIds changes the ids of the rows that were sorted wherever a reference is (cells, ranges, arguments, operands) and shares the rest', () => {
    const tree: StableFormulaNode = { type: 'operator', operator: '+', left: { type: 'function', functionName: 'SUM', args: [range('a', 'b'), cell('z')] }, right: cell('a') };
    const moved = moveAstRowIds(tree, new Map([['a', 'A'], ['b', 'B']])) as StableFormulaNode;
    expect(moved.left?.args?.[0].rangeRef).toMatchObject({ start: { rowId: 'A' }, end: { rowId: 'B' } });
    expect(moved.left?.args?.[1]).toBe((tree.left as StableFormulaNode).args?.[1]);
    expect(moved.right?.cellRef?.rowId).toBe('A');
    expect(moveAstRowIds(tree, new Map([['nothing', 'x']]))).toBeUndefined();
    // (a range with one corner among them)
    expect(moveAstRowIds(range('a', 'q'), new Map([['q', 'Q']]))?.rangeRef).toMatchObject({ start: { rowId: 'a' }, end: { rowId: 'Q' } });
    expect(moveAstRowIds({ type: 'number', value: 1 }, new Map([['a', 'A']]))).toBeUndefined();
  });

  it('retargetAstCellsForDelete moves a relative reference to a deleted line to the line after it (before it at the end), and leaves absolute ones, other lines and the corners of ranges', () => {
    const fx = new CfFixture();
    const rowIds = [0, 1, 2, 3].map((i) => fx.sheet.ensureRowId(i));
    const colIds = [0, 1, 2, 3].map((i) => fx.sheet.ensureColId(i));
    const edit = (axis: 'row' | 'col', start: number, count: number) => ({ axis, kind: 'delete' as const, start, count });
    const tree: StableFormulaNode = { type: 'operator', operator: '+', left: cell(rowIds[1], colIds[1]), right: { type: 'function', functionName: 'SUM', args: [cell(rowIds[2], colIds[0], { rowAbsolute: true }), range(rowIds[1], rowIds[3]), cell('*')] } };
    const out = retargetAstCellsForDelete(tree, fx.sheet, edit('row', 1, 1)) as StableFormulaNode;
    expect(out.left?.cellRef?.rowId).toBe(rowIds[2]);
    // (an absolute reference, a range and a line that is not deleted stay)
    expect(out.right).toBe(tree.right);
    expect(retargetAstCellsForDelete(cell(rowIds[0], colIds[0]), fx.sheet, edit('row', 1, 1))).toBeUndefined();
    // (the column axis, and a block that reaches the end of the sheet: the line before it)
    const last = fx.sheet.colCount - 1;
    const lastCol = fx.sheet.ensureColId(last);
    expect((retargetAstCellsForDelete(cell(rowIds[0], lastCol), fx.sheet, edit('col', last, 1)) as StableFormulaNode).cellRef?.colId).toBe(fx.sheet.ensureColId(last - 1));
    expect((retargetAstCellsForDelete(cell(rowIds[0], colIds[1]), fx.sheet, edit('col', 1, 2)) as StableFormulaNode).cellRef?.colId).toBe(colIds[3]);
    // (nothing is left to take its place: the sheet's only rows are deleted)
    expect(retargetAstCellsForDelete(cell(rowIds[0]), fx.sheet, edit('row', 0, fx.sheet.rowCount))).toBeUndefined();
  });
});
