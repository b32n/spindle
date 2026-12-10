import type { DvHost, DvRunner } from './dv-check';
import { createDvChecker } from './dv-check';
import type { DvRule, ResolvedDvRule } from './data-validation';
import type { StableFormulaNode } from './formula-parser/stable-ast';
import { DvFixture } from './test-support/dv-fixtures';

// The checker over a host that is not the workbook: rules that are not what the model would hold (a list with no source, a bound with no operator), a runner that gives what the engine would not (objects, nothing), and a
// tree deeper than a rule may have. The model refuses such rules and the engine does not give such values, so the checker is tried with stand-ins: it answers, and never throws.

const range = { startRow: 0, startCol: 0, endRow: 9, endCol: 0 };
const resolved = (rule: Partial<DvRule> & { type: DvRule['type'] }): ResolvedDvRule => ({ rule: { id: 'v00001', ranges: [], showErrorMessage: true, ...rule } as DvRule, ranges: [range], anchor: { row: 0, col: 0 } });

function host(rule: ResolvedDvRule, run: (node: unknown) => unknown = () => 1): DvHost {
  const runner: DvRunner = { compile: (ast) => ast, run: (node) => run(node), runWith: (node) => run(node), overRoom: () => false };
  const sheet = { getDataValidations: () => [rule], getDvVersion: () => 'v', getDvSettings: () => undefined, cells: { size: 0 }, entries: () => [][Symbol.iterator]() };
  return { sheet: sheet as never, runner: () => runner, dateSystem: () => 1900 };
}
const ast = (): StableFormulaNode => ({ type: 'number', value: 1 }) as StableFormulaNode;
const f = (text = '1') => ({ text, ast: ast() });

describe('a rule that is not what the model would hold', () => {
  it('a list with no source and no items, a custom rule with no formula, and a comparing rule with no operator or no bound are not applicable: the entry is allowed', () => {
    for (const rule of [{ type: 'list' as const }, { type: 'custom' as const }, { type: 'whole' as const }, { type: 'whole' as const, operator: 'equal' as const }, { type: 'none' as const, formula1: f() }]) {
      const c = createDvChecker(host(resolved(rule)));
      expect(c.check(0, 0, 'x').ok).toBe(true);
    }
    const noSource = createDvChecker(host(resolved({ type: 'list' })));
    expect(noSource.check(0, 0, 'x')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(noSource.options(0, 0)).toBeUndefined();
    expect(createDvChecker(host(resolved({ type: 'custom' }))).check(0, 0, 'x')).toMatchObject({ ok: true, note: 'notApplied' });
    expect(createDvChecker(host(resolved({ type: 'whole', formula1: f() }))).check(0, 0, 'x')).toMatchObject({ ok: true, note: 'notApplied' });
  });
});

describe('a runner that gives what the engine would not', () => {
  it('a list of objects, nothing and a boolean offers the items that are text, numbers or booleans, and skips the rest', () => {
    const c = createDvChecker(host(resolved({ type: 'list', formula1: f() }), () => [[{ a: 1 }, 5, undefined, true, null, 'x', () => 1, '']]));
    expect(c.options(0, 0)).toMatchObject({ options: ['5', 'true', 'x'], total: 3 });
    expect(c.check(0, 0, 'TRUE').ok).toBe(true);
    expect(c.check(0, 0, 'y').ok).toBe(false);
  });

  it('a bound that is an object, an empty array or a list of values is read as its first value, or is not a number', () => {
    const rule = resolved({ type: 'whole', operator: 'between', formula1: f(), formula2: f() });
    expect(createDvChecker(host(rule, () => [[3]])).check(0, 0, '3').ok).toBe(true);
    expect(createDvChecker(host(rule, () => [])).check(0, 0, '3')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(createDvChecker(host(rule, () => ({}))).check(0, 0, '3')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(createDvChecker(host(rule, () => 'Infinity')).check(0, 0, '3')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(createDvChecker(host(rule, () => '  ')).check(0, 0, '3')).toMatchObject({ ok: true, note: 'unevaluable' });
    expect(createDvChecker(host(rule, () => Infinity)).check(0, 0, '3')).toMatchObject({ ok: true, note: 'unevaluable' });
  });

  it('a bound that is the text of a number, a date or a time is that number', () => {
    const t = (text: string, entry: string): boolean => createDvChecker(host(resolved({ type: 'decimal', operator: 'equal', formula1: f() }), () => text)).check(0, 0, entry).ok;
    expect(t('5', '5')).toBe(true);
    expect(t('2024-01-15', '45306')).toBe(true);
    expect(t('12:00', '0.5')).toBe(true);
    expect(t('5', '6')).toBe(false);
  });
});

describe('a tree deeper than a rule may have', () => {
  it('is not run (the cost model gives it an infinite cost): the entry is allowed and it is counted', () => {
    let deep: StableFormulaNode = { type: 'number', value: 1 } as StableFormulaNode;
    for (let i = 0; i < 300; i++) deep = { type: 'function', functionName: 'ABS', args: [deep] } as StableFormulaNode;
    let runs = 0;
    const c = createDvChecker(host(resolved({ type: 'list', formula1: { text: 'x', ast: deep } }), () => (runs++, ['a'])));
    expect(c.check(0, 0, 'a')).toMatchObject({ ok: true, note: 'tooExpensive' });
    expect(runs).toBe(0);
    expect(c.status.tooExpensive).toBe(1);
  });
});

describe('the size of the sheet, asked for once for an operation', () => {
  it('is worked out once for the formulas that need it, and counts only cells that hold something', () => {
    const fx = new DvFixture();
    fx.wb.setCellValue(undefined, 3, 1, 5);
    fx.wb.setCell(undefined, 8, 1, {});
    fx.add('custom', { f1: 'SUM(B:B)>0', ranges: [[0, 0, 0, 0]], flags: { showErrorMessage: true } });
    fx.add('custom', { f1: 'COUNT(B:B)>0', ranges: [[1, 0, 1, 0]], flags: { showErrorMessage: true } });
    const c = fx.checker();
    expect(c.check(0, 0, 'x').ok).toBe(true);
    expect(c.check(1, 0, 'x').ok).toBe(true);
    expect(c.status.tooExpensive).toBe(0);
  });
});
