import { FormulaParser } from './formula-parser/parser';
import { renderStableAst, StableRefDeletedError, type StableFormulaNode } from './formula-parser/stable-ast';
import type { ParsedFormulaNode } from './formula-parser/types';
import {
  DefinedNameError,
  DefinedNameTable,
  MAX_NAME_COMMENT,
  assertValidName,
  buildNameAst,
  hasRelativeReference,
  parseDefinition,
  expandNames,
  hasRoomForName,
  lookupName,
  nameKey,
  nameText,
  sanitizeNameData,
  type NameEntry,
  type NameExpansionContext,
} from './defined-names';
import { WorkbookImpl } from './workbook';

describe('sanitizeNameData', () => {
  it('gives the built-in names the case Excel writes', () => {
    expect(sanitizeNameData({ name: '_xlnm.print_area', scope: 's', refersTo: '1' })?.name).toBe('_xlnm.Print_Area');
    expect(sanitizeNameData({ name: '_XLNM.PRINT_TITLES', scope: 's', refersTo: '1' })?.name).toBe('_xlnm.Print_Titles');
  });

  it('keeps the five known fields of a valid name, trims and strips the = of a definition', () => {
    expect(sanitizeNameData({ name: 'Total', refersTo: ' = Sheet1!$A$1 ', scope: 'sheet_1', hidden: true, comment: 'c' })).toEqual({
      name: 'Total',
      refersTo: 'Sheet1!$A$1',
      scope: 'sheet_1',
      hidden: true,
      comment: 'c',
    });
    expect(sanitizeNameData({ name: 'T', refersTo: '1', hidden: false, comment: '' })).toEqual({ name: 'T', refersTo: '1' });
    expect(sanitizeNameData({ name: 'T', refersTo: '1', extra: 'x', __proto__: { polluted: true } })).toEqual({ name: 'T', refersTo: '1' });
  });

  it('cuts a comment to 255 characters and keeps only a text comment', () => {
    expect(sanitizeNameData({ name: 'T', refersTo: '1', comment: 'x'.repeat(400) })?.comment).toHaveLength(MAX_NAME_COMMENT);
    expect(sanitizeNameData({ name: 'T', refersTo: '1', comment: 5 })).toEqual({ name: 'T', refersTo: '1' });
  });

  it.each([
    [null], [undefined], [5], ['x'], [true], [[]], [[{ name: 'T', refersTo: '1' }]], [{}],
    [{ name: 'T' }], [{ refersTo: '1' }], [{ name: 5, refersTo: '1' }], [{ name: 'T', refersTo: 5 }], [{ name: 'T', refersTo: '' }], [{ name: 'T', refersTo: '=' }],
    [{ name: 'T', refersTo: 'x'.repeat(8193) }], [{ name: 'A1', refersTo: '1' }], [{ name: '_xlnm.Print_Area', refersTo: '1' }], [{ name: '_xlnm.Foo', refersTo: '1', scope: 's' }],
    [{ name: 'T', refersTo: '1', scope: 5 }], [{ name: 'T', refersTo: '1', scope: '' }], [{ name: 'T', refersTo: '1', scope: 's'.repeat(129) }],
    [Object.create({ name: 'T', refersTo: '1' })],
  ])('refuses %j', (value) => {
    expect(sanitizeNameData(value)).toBeUndefined();
  });

  it('accepts a built-in only with a sheet, and names that are properties of Object.prototype', () => {
    expect(sanitizeNameData({ name: '_xlnm.Print_Area', refersTo: 'S!$A$1', scope: 's' })).toEqual({ name: '_xlnm.Print_Area', refersTo: 'S!$A$1', scope: 's' });
    for (const name of ['__proto__', 'constructor', 'toString']) expect(sanitizeNameData({ name, refersTo: '1' })?.name).toBe(name);
  });
});

describe('nameKey and the table', () => {
  it('keys a name by its scope and its folded name', () => {
    expect(nameKey('Total')).toBe('w:TOTAL');
    expect(nameKey('ß', 'sheet_1')).toBe('s:sheet_1:SS');
    expect(nameKey('total')).toBe(nameKey('TOTAL'));
  });

  it('resolves the sheet name before the workbook name, lists workbook names first then each sheet in order, and survives hostile names', () => {
    const t = new DefinedNameTable();
    const entry = (name: string, scope?: string): NameEntry => ({ name, refersTo: '1', ...(scope ? { scope } : {}) });
    t.set(entry('b'));
    t.set(entry('A'));
    t.set(entry('x', 's2'));
    t.set(entry('X', 's1'));
    t.set(entry('x'));
    t.set(entry('__proto__'));
    t.set(entry('constructor', 's1'));
    expect(t.size).toBe(7);
    expect(t.resolve('X', 's1')?.scope).toBe('s1');
    expect(t.resolve('X', 's3')?.scope).toBeUndefined();
    expect(t.resolve('X', undefined)?.scope).toBeUndefined();
    expect(t.resolve('nothing', 's1')).toBeUndefined();
    expect(t.has('__PROTO__')).toBe(true);
    expect(t.get('toString')).toBeUndefined();
    expect(t.sorted(['s2', 's1', 'gone']).map((e) => `${e.scope ?? '*'}:${e.name}`)).toEqual(['*:A', '*:b', '*:x', '*:__proto__', 's2:x', 's1:constructor', 's1:X']);
    expect(t.sorted([]).map((e) => e.name)).toEqual(['A', 'b', 'x', '__proto__']);
    expect([...t.values()]).toHaveLength(7);
    expect(t.delete('A')).toBe(true);
    expect(t.delete('A')).toBe(false);
    t.clear();
    expect(t.size).toBe(0);
    expect(hasRoomForName(t)).toBe(true);
  });

  it('assertValidName throws a DefinedNameError with a sentence', () => {
    expect(() => assertValidName('Fine')).not.toThrow();
    try {
      assertValidName('A1');
      throw new Error('did not throw');
    } catch (e) {
      expect(e).toBeInstanceOf(DefinedNameError);
      expect((e as DefinedNameError).code).toBe('invalid');
      expect((e as DefinedNameError).message).toMatch(/cell reference/);
    }
  });
});

describe('nameText', () => {
  it.each([
    ['Sheet1!$A$1', 'Sheet1!$A$1'],
    ['=Sheet1!$A$1', 'Sheet1!$A$1'],
    ['(Sheet1!$1:$2,Sheet1!$A:$A)', 'Sheet1!$1:$2,Sheet1!$A:$A'],
    ['(1+2)', '(1+2)'],
    ['(1)+(2)', '(1)+(2)'],
    ['(a,b)+(c,d)', '(a,b)+(c,d)'],
    ['("a,b")', '("a,b")'],
    ["('a)b'!A1,B1)", "'a)b'!A1,B1"],
    ['SUM(A1,B1)', 'SUM(A1,B1)'],
    ['((a,b),c)', '(a,b),c'],
    ['(f(a,b))', '(f(a,b))'],
    ['(a', '(a'],
    ['((a,b)', '((a,b)'],
  ])('%s -> %s', (rendered, expected) => {
    expect(nameText(rendered)).toBe(expected);
  });
});

describe('buildNameAst', () => {
  const parser = new FormulaParser();
  function sheets() {
    const wb = new WorkbookImpl('w', 'W');
    const home = wb.getSheet();
    wb.addSheet('Other');
    const resolver = { getSheet: (name?: string) => (name ? wb.sheets.get(wb.getSheetIdByName(name) ?? '') : undefined) };
    return { wb, home, resolver };
  }
  const text = (wb: WorkbookImpl, ast: StableFormulaNode | undefined, home = wb.getSheet()) =>
    ast && nameText(renderStableAst(ast, { getSheet: (n) => (n ? wb.sheets.get(wb.getSheetIdByName(n) ?? '') : undefined) }, home));

  it('puts the home sheet on references without one and keeps every reference as absolute as it was', () => {
    const { wb, home, resolver } = sheets();
    expect(text(wb, buildNameAst(parser, '$A$1:$B$2', resolver, home))).toBe('Sheet1!$A$1:$B$2');
    expect(text(wb, buildNameAst(parser, 'Other!$C$3+$A$1', resolver, home))).toBe('Other!$C$3+Sheet1!$A$1');
    expect(text(wb, buildNameAst(parser, 'SUM($B:$B)*2', resolver, home))).toBe('SUM(Sheet1!$B:$B)*2');
    expect(text(wb, buildNameAst(parser, '$1:$2', resolver, home))).toBe('Sheet1!$1:$2');
    expect(text(wb, buildNameAst(parser, '$A$1#', resolver, home))).toBe('Sheet1!$A$1#');
    expect(text(wb, buildNameAst(parser, '{1,2;3,4}', resolver, home))).toBe('{1,2;3,4}');
  });

  it('the print area and titles (`builtin`) are read as absolute whatever the text: there is no cell they are relative to', () => {
    const { wb, home, resolver } = sheets();
    expect(text(wb, buildNameAst(parser, 'A1:B2', resolver, home, true))).toBe('Sheet1!$A$1:$B$2');
    expect(text(wb, buildNameAst(parser, '1:2,A:A', resolver, home, true))).toBe('Sheet1!$1:$2,Sheet1!$A:$A');
    expect(buildNameAst(parser, 'A1:B2', resolver, home)).toBeUndefined();
  });

  it('refuses a definition with a relative reference (Excel reads it relative to the active cell): it is kept as text, never made absolute', () => {
    const { wb, home, resolver } = sheets();
    for (const text of ['A1', 'Other!A1', '$A1', 'A$1', '$A$1:B2', 'SUM(B:B)*2', 'SUM($B$1:$B$3)+A1', '1:2', 'Sheet1!$A:B', 'Sheet1!$A$1,Sheet1!B2', 'Sheet1:Other!A1', 'A1#', '-A1', 'A1%']) {
      expect([text, buildNameAst(parser, text, resolver, home)]).toEqual([text, undefined]);
      const ast = parseDefinition(parser, text);
      expect([text, ast !== undefined && hasRelativeReference(ast)]).toEqual([text, true]);
    }
    // a whole column has no row to be relative in, a whole row no column
    for (const text of ['$B:$B', '$1:$2', 'Sheet1!$A:$A,Sheet1!$1:$2', '$A$1', '1+2', 'Total*2']) {
      const ast = parseDefinition(parser, text);
      expect([text, ast !== undefined && hasRelativeReference(ast)]).toEqual([text, false]);
    }
    expect(wb.getSheet().name).toBe('Sheet1');
  });

  it('reads a list of references with commas as a union, and refuses what is neither', () => {
    const { wb, home, resolver } = sheets();
    expect(text(wb, buildNameAst(parser, 'Sheet1!$1:$2,Sheet1!$A:$A', resolver, home))).toBe('Sheet1!$1:$2,Sheet1!$A:$A');
    expect(buildNameAst(parser, '1+', resolver, home)).toBeUndefined();
    expect(buildNameAst(parser, 'Table1[Col]', resolver, home)).toBeUndefined();
    expect(buildNameAst(parser, '1,2', resolver, home)).toBeUndefined(); // a comma list of constants is not a union of references
    expect(buildNameAst(parser, 'a)+(b', resolver, home)).toBeUndefined();
  });

  it('keeps a reference to a sheet that is not there as a position, which resolves when the sheet appears', () => {
    const { wb, home, resolver } = sheets();
    const ast = buildNameAst(parser, 'Later!$B$2', resolver, home) as StableFormulaNode;
    expect(text(wb, ast)).toBe('Later!$B$2');
    expect(ast.cellRef?.unresolvedRow).toBe(1);
  });
});

describe('expandNames', () => {
  const entry = (name: string, ast: StableFormulaNode | undefined, scope?: string): NameEntry => ({ name, refersTo: '', ast, ...(scope ? { scope } : {}) });
  const stable: StableFormulaNode = { type: 'number', value: 1 };
  const num = (value: number): ParsedFormulaNode => ({ type: 'number', value });
  const variable = (value: string, scope?: string): ParsedFormulaNode => ({ type: 'variable', value, ...(scope ? { scope } : {}) });
  function ctx(bodies: Record<string, ParsedFormulaNode | 'deleted'>, table = new DefinedNameTable(), sheets: Record<string, string> = { Other: 's2' }): NameExpansionContext {
    for (const key of Object.keys(bodies)) if (!table.has(key)) table.set(entry(key, stable));
    return {
      table,
      sheetIdOf: (n) => sheets[n],
      numeric: (e) => {
        const body = bodies[e.name];
        if (body === 'deleted') throw new StableRefDeletedError();
        return body;
      },
    };
  }

  it('returns the tree itself when it names nothing, and shares what it does not change', () => {
    const tree: ParsedFormulaNode = { type: 'operator', operator: '+', left: num(1), right: { type: 'function', functionName: 'SUM', args: [num(2), num(3)] } };
    expect(expandNames(tree, 's1', ctx({}))).toBe(tree);
    const mixed: ParsedFormulaNode = { type: 'operator', operator: '+', left: variable('A'), right: tree };
    const out = expandNames(mixed, 's1', ctx({ A: num(5) }));
    expect(out).toEqual({ type: 'operator', operator: '+', left: num(5), right: tree });
    expect(out.right).toBe(tree);
  });

  it('replaces a name in arguments, on both sides, and in a name of a name', () => {
    const out = expandNames({ type: 'function', functionName: 'SUM', args: [variable('A'), variable('b')] }, 's1', ctx({ A: num(1), B: { type: 'operator', operator: '*', left: variable('A'), right: num(3) } }));
    expect(out).toEqual({ type: 'function', functionName: 'SUM', args: [num(1), { type: 'operator', operator: '*', left: num(1), right: num(3) }] });
  });

  it('leaves a name that is missing, text only, a cycle or too deep as it is (#NAME?), and expands only so much of a name that doubles', () => {
    const t = new DefinedNameTable();
    t.set(entry('Text', undefined));
    expect(expandNames(variable('nope'), 's1', ctx({}, t))).toEqual(variable('nope'));
    expect(expandNames(variable('Text'), 's1', ctx({}, t))).toEqual(variable('Text'));
    expect(expandNames(variable('A'), 's1', ctx({ A: variable('B'), B: variable('A') }))).toEqual(variable('A'));
    const bodies: Record<string, ParsedFormulaNode> = {};
    for (let i = 0; i < 40; i++) bodies[`D${i}`] = variable(`D${i + 1}`);
    bodies.D40 = num(1);
    expect(expandNames(variable('D0'), 's1', ctx(bodies))).toEqual(variable('D32')); // the depth limit: 32 names deep
    const doubling: Record<string, ParsedFormulaNode> = { N0: num(1) };
    for (let i = 1; i <= 30; i++) doubling[`N${i}`] = { type: 'operator', operator: '+', left: variable(`N${i - 1}`), right: variable(`N${i - 1}`) };
    const walk = (n: ParsedFormulaNode): number => 1 + (n.left ? walk(n.left) : 0) + (n.right ? walk(n.right) : 0);
    const big = expandNames(variable('N30'), 's1', ctx(doubling));
    expect(walk(big)).toBeLessThan(2000); // the budget: not 2^31 leaves
  });

  it('a name whose reference is gone, and a sheet-qualified name of a sheet that is gone, are #REF!', () => {
    expect(expandNames(variable('Gone'), 's1', ctx({ Gone: 'deleted' }))).toEqual({ type: 'error', value: '#REF!' });
    expect(expandNames(variable('X', 'Missing'), 's1', ctx({ X: num(1) }))).toEqual({ type: 'error', value: '#REF!' });
  });

  it('rethrows what is not a deleted reference', () => {
    const c = ctx({ A: num(1) });
    c.numeric = () => {
      throw new Error('boom');
    };
    expect(() => expandNames(variable('A'), 's1', c)).toThrow('boom');
  });

  it('lookupName: the formula sheet, or the sheet the name is written with (and the workbook name behind it)', () => {
    const t = new DefinedNameTable();
    t.set(entry('X', stable));
    t.set(entry('X', stable, 's2'));
    const c = { table: t, sheetIdOf: (n: string) => (n === 'Other' ? 's2' : n === 'Third' ? 's3' : undefined) };
    expect(lookupName({ value: 'x' }, 's1', c)).toBe(t.get('X'));
    expect(lookupName({ value: 'x' }, 's2', c)).toBe(t.get('X', 's2'));
    expect(lookupName({ value: 'x', scope: 'Other' }, 's1', c)).toBe(t.get('X', 's2'));
    expect(lookupName({ value: 'x', scope: 'Third' }, 's1', c)).toBe(t.get('X'));
    expect(lookupName({ value: 'x', scope: 'Nowhere' }, 's1', c)).toBe('ref');
    expect(lookupName({ value: 'zz' }, undefined, c)).toBeUndefined();
  });
});

describe('DefinedNameTable.replaceWith', () => {
  const entry = (name: string, scope?: string): NameEntry => ({ name, scope, refersTo: '1' }) as NameEntry;

  it('makes the table hold the entries of the other, in its order, and drops its own', () => {
    const mine = new DefinedNameTable();
    mine.set(entry('Old'));
    const other = new DefinedNameTable();
    other.set(entry('B'));
    other.set(entry('A', 's1'));
    mine.replaceWith(other);
    expect(mine.has('Old')).toBe(false);
    expect(Array.from(mine.values()).map((e) => e.name)).toEqual(['B', 'A']);
    expect(mine.get('A', 's1')).toBe(other.get('A', 's1'));
    // the two tables are separate afterwards
    other.clear();
    expect(mine.size).toBe(2);
  });
});
