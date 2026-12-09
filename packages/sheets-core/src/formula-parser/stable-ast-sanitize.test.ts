import { WorkbookImpl } from '../workbook';
import type { StableFormulaNode } from './stable-ast';
import { MAX_STABLE_AST_DEPTH, MAX_STABLE_AST_NODES, sanitizeStableAst } from './stable-ast-sanitize';

// The tree of a conditional format's formula crosses the shared document as JSON, so a peer can write anything in its place: the tree is rebuilt node by node, and what is not valid is refused as a whole.

const ref = { rowId: 'r1', colId: 'c1', rowAbsolute: false, colAbsolute: true };
const cell = (extra: object = {}): unknown => ({ type: 'cell', cellRef: { ...ref, ...extra } });
const num = (value: number): StableFormulaNode => ({ type: 'number', value });
const parsed = (json: string): unknown => JSON.parse(json);

/** The trees the engine itself makes for a formula (what an import and a peer's own write hold). */
function treeOf(formula: string): StableFormulaNode {
  const wb = new WorkbookImpl('wb', 'WB');
  wb.addSheet('Other');
  wb.addSheet('Third');
  wb.setFormula(undefined, 0, 0, formula);
  return wb.getCell(undefined, 0, 0)?.formulaAst as StableFormulaNode;
}

describe('sanitizeStableAst keeps every tree the engine makes, rebuilt', () => {
  it.each([
    '=1+2*3',
    '=A2*-B3',
    '=-A1+5%',
    '="a ""quoted"" text"&B1',
    '=SUM(A1:A9)/COUNT(B:B)',
    '=SUM(2:3)',
    '=IF(AND(A1>1,B1<=5),"yes",TRUE())',
    '=Other!B2+SUM(Other!A1:A3)',
    '=SUM(Other:Third!A1)',
    '=SUM(Other:Third!A1:B2)',
    '=SUM({1,2;3,4})',
    '=SUM({"a",TRUE,#N/A})',
    '=MAX(,A1)',
    '=@A1:A3',
    '=SUM((A1:A2,C1))',
    '=SUM(A1:A2 B1:C1)',
    '=Total+Other!Local',
    '=A1#',
    '=Missing!B2',
  ])('%s', (formula) => {
    const tree = treeOf(formula);
    const clean = sanitizeStableAst(tree);
    expect(clean).toEqual(tree);
    // (nothing is shared: the result is a tree of its own)
    expect(clean).not.toBe(tree);
    if (tree.left && clean?.left) expect(clean.left).not.toBe(tree.left);
  });

  it('keeps the position a reference to a sheet that did not exist is kept at, and a whole-row range', () => {
    const tree = treeOf('=Missing!B2+SUM(3:4)');
    expect(JSON.stringify(sanitizeStableAst(tree))).toContain('unresolvedRow');
    expect(sanitizeStableAst(tree)).toEqual(tree);
  });
});

describe('sanitizeStableAst refuses what is not a tree', () => {
  it.each([
    ['null', null],
    ['a string', 'A1'],
    ['a number', 5],
    ['an array', [{ type: 'number', value: 1 }]],
    ['no type', { value: 1 }],
    ['a type that is not one', { type: 'script', value: 1 }],
    ['a type that is a prototype name', { type: 'constructor' }],
    ['a number that is NaN', { type: 'number', value: Number.NaN }],
    ['a number that is infinite', { type: 'number', value: Infinity }],
    ['a number that is text', { type: 'number', value: '1' }],
    ['a string that is a number', { type: 'string', value: 1 }],
    ['a string that is too long', { type: 'string', value: 'x'.repeat(256) }],
    ['an error that is not text', { type: 'error', value: 5 }],
    ['a cell without a reference', { type: 'cell' }],
    ['a cell whose reference is not an object', { type: 'cell', cellRef: 'A1' }],
    ['a reference without ids', { type: 'cell', cellRef: { rowAbsolute: true, colAbsolute: true } }],
    ['a reference with the id __proto__', cell({ rowId: '__proto__' })],
    ['a reference with the id constructor', cell({ colId: 'constructor' })],
    ['a reference with an id that is a number', cell({ rowId: 5 })],
    ['a reference with an id that is too long', cell({ rowId: 'x'.repeat(65) })],
    ['a reference whose flag is not a boolean', cell({ rowAbsolute: 1 })],
    ['a reference with a sheet name that is not text', cell({ sheetName: 5 })],
    ['a reference with an empty sheet name', cell({ sheetName: '' })],
    ['a reference with a sheet name that is too long', cell({ sheetName: 'x'.repeat(256) })],
    ['a reference with only one unresolved position', cell({ unresolvedRow: 1 })],
    ['a reference with an unresolved position that is not a whole number', cell({ unresolvedRow: 1.5, unresolvedCol: 1 })],
    ['a reference with an unresolved position past the sheet', cell({ unresolvedRow: 2_000_000, unresolvedCol: 1 })],
    ['a range without a range', { type: 'range' }],
    ['a range without an end', { type: 'range', rangeRef: { start: ref } }],
    ['a range that is whole in an axis that is not one', { type: 'range', rangeRef: { start: ref, end: ref, whole: 'sheet' } }],
    ['a 3D reference with both a cell and a range', { type: 'ref3d', cellRef: { ...ref, sheetName: 'A' }, rangeRef: { start: ref, end: ref }, sheetEnd: 'B' }],
    ['a 3D reference with neither', { type: 'ref3d', sheetEnd: 'B' }],
    ['a 3D reference without its last sheet', { type: 'ref3d', cellRef: { ...ref, sheetName: 'A' } }],
    ['a 3D reference without its first sheet', { type: 'ref3d', cellRef: ref, sheetEnd: 'B' }],
    ['a 3D range without its first sheet', { type: 'ref3d', rangeRef: { start: ref, end: ref }, sheetEnd: 'B' }],
    ['a 3D cell with a broken reference', { type: 'ref3d', cellRef: 5, sheetEnd: 'B' }],
    ['a 3D range with a broken range', { type: 'ref3d', rangeRef: 5, sheetEnd: 'B' }],
    ['a name that is empty', { type: 'variable', value: '' }],
    ['a name with a scope that is empty', { type: 'variable', value: 'N', scope: '' }],
    ['a function that is not in the catalog', { type: 'function', functionName: 'EVIL', args: [] }],
    ['a function named after a prototype member', { type: 'function', functionName: 'toString', args: [] }],
    ['a function without arguments', { type: 'function', functionName: 'SUM' }],
    ['a function whose arguments are not an array', { type: 'function', functionName: 'SUM', args: { length: 1 } }],
    ['a function with an argument that is not a tree', { type: 'function', functionName: 'SUM', args: [5] }],
    ['an operator that is not one', { type: 'operator', operator: '**', left: num(1), right: num(1) }],
    ['an operator named after a prototype member', { type: 'operator', operator: 'constructor', left: num(1), right: num(1) }],
    ['an operator without a side', { type: 'operator', operator: '+', left: num(1) }],
    ['a percent without an operand', { type: 'percent' }],
    ['an implicit intersection with a bad operand', { type: 'implicit', left: 5 }],
    ['an array that is empty', { type: 'array', value: [] }],
    ['an array that is not a matrix', { type: 'array', value: [1, 2] }],
    ['an array with an empty row', { type: 'array', value: [[]] }],
    ['an array that is ragged', { type: 'array', value: [[1, 2], [3]] }],
    ['an array holding NaN', { type: 'array', value: [[Number.NaN]] }],
    ['an array holding an object', { type: 'array', value: [[{ a: 1 }]] }],
    ['an array holding a long string', { type: 'array', value: [['x'.repeat(256)]] }],
    ['an array holding an error that is not text', { type: 'array', value: [[{ error: 5 }]] }],
    ['an array holding undefined', { type: 'array', value: [[undefined]] }],
  ])('%s', (_name, value) => {
    expect(sanitizeStableAst(value)).toBeUndefined();
  });

  it('reads own properties only: an object with another prototype is no tree', () => {
    expect(sanitizeStableAst(Object.create({ type: 'number', value: 1 }))).toBeUndefined();
    const node = Object.create({ value: 7 }) as Record<string, unknown>;
    node.type = 'number';
    expect(sanitizeStableAst(node)).toEqual({ type: 'number' });
  });

  it('drops what is not a field of the node, and never copies __proto__, constructor or toString from a peer', () => {
    const peer = parsed('{"type":"operator","operator":"+","__proto__":{"polluted":true},"constructor":{"x":1},"toString":"x","left":{"type":"number","value":1,"extra":[1]},"right":{"type":"number","value":2,"cellRef":{"rowId":"r"}}}');
    const clean = sanitizeStableAst(peer) as StableFormulaNode;
    expect(clean).toEqual({ type: 'operator', operator: '+', left: { type: 'number', value: 1 }, right: { type: 'number', value: 2 } });
    expect(Object.keys(clean).sort()).toEqual(['left', 'operator', 'right', 'type']);
    expect(Object.prototype.hasOwnProperty.call(clean, '__proto__')).toBe(false);
    expect(({} as { polluted?: boolean }).polluted).toBeUndefined();
    // a reference's own extra keys too
    const withKeys = sanitizeStableAst(parsed('{"type":"cell","cellRef":{"rowId":"a","colId":"b","rowAbsolute":true,"colAbsolute":false,"__proto__":{"p":1},"hostile":1}}')) as StableFormulaNode;
    expect(withKeys.cellRef).toEqual({ rowId: 'a', colId: 'b', rowAbsolute: true, colAbsolute: false });
  });

  it('a field that does not belong to the type is dropped (a number with a function name)', () => {
    expect(sanitizeStableAst({ type: 'number', value: 3, functionName: 'SUM', args: [num(1)] })).toEqual({ type: 'number', value: 3 });
  });
});

describe('sanitizeStableAst bounds the tree', () => {
  const chain = (depth: number): StableFormulaNode => {
    let node: StableFormulaNode = num(1);
    for (let i = 1; i < depth; i++) node = { type: 'percent', left: node };
    return node;
  };

  it('allows the deepest tree and refuses one level more', () => {
    expect(sanitizeStableAst(chain(MAX_STABLE_AST_DEPTH))).toBeDefined();
    expect(sanitizeStableAst(chain(MAX_STABLE_AST_DEPTH + 1))).toBeUndefined();
    expect(sanitizeStableAst(chain(100_000))).toBeUndefined();
  });

  it('allows the most nodes and refuses one more (a function with that many arguments, an array constant)', () => {
    const args = (n: number): StableFormulaNode => ({ type: 'function', functionName: 'SUM', args: Array.from({ length: n }, () => num(1)) });
    expect(sanitizeStableAst(args(MAX_STABLE_AST_NODES - 1))).toBeDefined();
    expect(sanitizeStableAst(args(MAX_STABLE_AST_NODES))).toBeUndefined();
    expect(sanitizeStableAst(args(100_000))).toBeUndefined();
    const cells = (rows: number, cols: number): unknown => ({ type: 'array', value: Array.from({ length: rows }, () => Array.from({ length: cols }, () => 1)) });
    expect(sanitizeStableAst(cells(1, MAX_STABLE_AST_NODES - 1))).toBeDefined();
    expect(sanitizeStableAst(cells(1, MAX_STABLE_AST_NODES))).toBeUndefined();
    expect(sanitizeStableAst(cells(MAX_STABLE_AST_NODES, 1))).toBeUndefined();
    expect(sanitizeStableAst(cells(100_000, 1))).toBeUndefined();
  });

  it('a lower bound can be asked for and a higher one is not given', () => {
    const args = { type: 'function', functionName: 'SUM', args: [num(1), num(2), num(3)] };
    expect(sanitizeStableAst(args, 4)).toBeDefined();
    expect(sanitizeStableAst(args, 3)).toBeUndefined();
    expect(sanitizeStableAst(chain(5), 1_000_000)).toBeDefined();
    const wide = { type: 'function', functionName: 'SUM', args: Array.from({ length: MAX_STABLE_AST_NODES }, () => num(1)) };
    expect(sanitizeStableAst(wide, 1_000_000)).toBeUndefined();
  });

  it('refuses a cycle (the depth bound ends it) and a tree that shares one node many times (every use counts)', () => {
    const loop: Record<string, unknown> = { type: 'percent' };
    loop.left = loop;
    expect(sanitizeStableAst(loop)).toBeUndefined();
    const arms: Record<string, unknown> = { type: 'operator', operator: '+' };
    arms.left = arms;
    arms.right = arms;
    expect(sanitizeStableAst(arms)).toBeUndefined();
    // a diamond of 20 levels would be a million nodes if it were walked in full
    let shared: StableFormulaNode = num(1);
    for (let i = 0; i < 20; i++) shared = { type: 'operator', operator: '+', left: shared, right: shared };
    expect(sanitizeStableAst(shared)).toBeUndefined();
  });

  it('refuses long names and strings of a name, but keeps a string of the longest length', () => {
    expect(sanitizeStableAst({ type: 'string', value: 'x'.repeat(255) })).toBeDefined();
    expect(sanitizeStableAst({ type: 'variable', value: 'x'.repeat(256) })).toBeUndefined();
    expect(sanitizeStableAst({ type: 'function', functionName: 'S'.repeat(65), args: [] })).toBeUndefined();
  });
});
