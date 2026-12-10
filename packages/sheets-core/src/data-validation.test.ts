import {
  MAX_DV_INLINE_CHARS,
  MAX_DV_INLINE_ITEMS,
  MAX_DV_MESSAGE,
  MAX_DV_RANGES_PER_RULE,
  MAX_DV_RULES_PER_SHEET,
  MAX_DV_TITLE,
  capDvForRoom,
  compareDvRules,
  dvFormulasOf,
  dvRuleIdAt,
  dvRulesOf,
  inlineListText,
  mapDvFormulas,
  mapDvTrees,
  parseInlineList,
  resolveDvRules,
  sanitizeDvRule,
  sanitizeDvRules,
  sanitizeDvSettings,
  validInlineItems,
  type DvRule,
} from './data-validation';
import { DvFixture } from './test-support/dv-fixtures';

const ID = (n: number): string => `v${String(n).padStart(5, '0')}`;
const R = { startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c1' };
const base = (extra: Record<string, unknown> = {}): Record<string, unknown> => ({ id: ID(1), ranges: [R], type: 'custom', formula1: { text: 'A1>0' }, ...extra });

describe('a list typed into a rule', () => {
  it.each([
    ['"Yes,No,Maybe"', ['Yes', 'No', 'Maybe']],
    ['  "a"  ', ['a']],
    ['"a, b"', ['a', ' b']],
    ['"a,,b"', ['a', '', 'b']],
    ['"say ""hi"",ok"', ['say "hi"', 'ok']],
    ['"1,2,3"', ['1', '2', '3']],
  ])('%s is read as its items', (text, items) => {
    expect(parseInlineList(text)).toEqual(items);
  });

  it.each([
    ['A1:A5'],
    ['Names'],
    ['""'],
    ['"'],
    ['"a"&"b"'],
    ['"a"b"'],
    ['"a""'],
    ['"a"x'],
    ['x"a"'],
  ])('%s is a formula, not a typed list', (text) => {
    expect(parseInlineList(text)).toBeUndefined();
  });

  it('is a formula when it has 129 items in 255 characters or fewer (128 commas)', () => {
    expect(parseInlineList(`"${','.repeat(MAX_DV_INLINE_ITEMS)}"`)).toBeUndefined();
  });

  it('is a formula when it is over what a typed list holds: 256 characters, or 129 items', () => {
    expect(parseInlineList('"' + 'x'.repeat(MAX_DV_INLINE_CHARS + 1) + '"')).toBeUndefined();
    expect(parseInlineList(`"${Array.from({ length: MAX_DV_INLINE_ITEMS + 1 }, () => 'a').join(',')}"`)).toBeUndefined();
  });

  it('is read at the limits (255 characters, 128 items) and written back with a doubled quote, so reading what was written gives the items again', () => {
    const wide = 'x'.repeat(MAX_DV_INLINE_CHARS);
    expect(parseInlineList(`"${wide}"`)).toEqual([wide]);
    const many = Array.from({ length: MAX_DV_INLINE_ITEMS }, () => '');
    expect(parseInlineList(`"${','.repeat(MAX_DV_INLINE_ITEMS - 1)}"`)).toEqual(many);
    for (const items of [['a', 'b"c'], ['"'], ['a', ' b ', '']]) expect(parseInlineList(inlineListText(items))).toEqual(items);
    expect(inlineListText(['a', 'b"c'])).toBe('"a,b""c"');
  });

  it.each([
    [['a'], true],
    [['a', 'b'], true],
    [[], false],
    [[''], false],
    [['', ''], true],
    [['a,b'], false],
    [[1], false],
    ['a', false],
    [undefined, false],
  ])('validInlineItems(%j) is %s', (items, ok) => {
    expect(validInlineItems(items)).toBe(ok);
  });

  it('holds at most 128 items and 255 characters in all, the commas between them counting', () => {
    expect(validInlineItems(new Array(MAX_DV_INLINE_ITEMS + 1).fill('a'))).toBe(false);
    expect(validInlineItems(['x'.repeat(MAX_DV_INLINE_CHARS)])).toBe(true);
    expect(validInlineItems(['x'.repeat(MAX_DV_INLINE_CHARS + 1)])).toBe(false);
    expect(validInlineItems(['x'.repeat(MAX_DV_INLINE_CHARS - 1), 'y'])).toBe(false);
  });
});

describe('a rule rebuilt from what a file, a peer or a saved document holds', () => {
  it('keeps every field of each type, the comparing types with their operator (between when there is none) and the others with none', () => {
    const kinds: Array<[Record<string, unknown>, Record<string, unknown>]> = [
      [{ type: 'none', formula1: undefined }, { type: 'none' }],
      [{ type: 'whole', formula1: { text: '1' }, formula2: { text: '9' } }, { type: 'whole', operator: 'between', formula1: { text: '1' }, formula2: { text: '9' } }],
      [{ type: 'decimal', operator: 'greaterThan', formula1: { text: '1' } }, { type: 'decimal', operator: 'greaterThan', formula1: { text: '1' } }],
      [{ type: 'date', operator: 'notBetween', formula1: { text: '1' }, formula2: { text: '2' } }, { type: 'date', operator: 'notBetween', formula1: { text: '1' }, formula2: { text: '2' } }],
      [{ type: 'time', operator: 'lessThanOrEqual', formula1: { text: '0.5' } }, { type: 'time', operator: 'lessThanOrEqual', formula1: { text: '0.5' } }],
      [{ type: 'textLength', operator: 'equal', formula1: { text: '3' } }, { type: 'textLength', operator: 'equal', formula1: { text: '3' } }],
      [{ type: 'list', items: ['a', 'b'], formula1: undefined }, { type: 'list', items: ['a', 'b'] }],
      [{ type: 'list', formula1: { text: '$A$1:$A$3' } }, { type: 'list', formula1: { text: '$A$1:$A$3' } }],
      [{ type: 'custom' }, { type: 'custom', formula1: { text: 'A1>0' } }],
    ];
    for (const [given, want] of kinds) {
      const clean = sanitizeDvRule(base(given));
      expect(clean).toMatchObject({ id: ID(1), ranges: [R], ...want });
      // (rebuilt: nothing but the model's fields)
      expect(Object.keys(clean as object).sort()).toEqual([...new Set(['id', 'ranges', ...Object.keys(want)])].sort());
    }
  });

  it('keeps the flags, the messages, the error style and the IME mode, and leaves out what is not valid for them', () => {
    const clean = sanitizeDvRule(
      base({ allowBlank: true, hideDropDown: true, showInputMessage: true, showErrorMessage: true, errorStyle: 'warning', errorTitle: 'T', error: 'E', promptTitle: 'PT', prompt: 'P', imeMode: 'hiragana' })
    );
    expect(clean).toMatchObject({ allowBlank: true, hideDropDown: true, showInputMessage: true, showErrorMessage: true, errorStyle: 'warning', errorTitle: 'T', error: 'E', promptTitle: 'PT', prompt: 'P', imeMode: 'hiragana' });
    const junk = sanitizeDvRule(base({ allowBlank: 1, hideDropDown: 'true', showInputMessage: false, showErrorMessage: null, errorStyle: 'stop', errorTitle: '', error: 5, promptTitle: 'x'.repeat(MAX_DV_TITLE + 1), prompt: 'x'.repeat(MAX_DV_MESSAGE + 1), imeMode: 'bogus' }));
    expect(junk).toEqual({ id: ID(1), ranges: [R], type: 'custom', formula1: { text: 'A1>0' } });
    // (the limits themselves are valid)
    expect(sanitizeDvRule(base({ errorTitle: 'x'.repeat(MAX_DV_TITLE), error: 'y'.repeat(MAX_DV_MESSAGE) }))).toMatchObject({ errorTitle: 'x'.repeat(MAX_DV_TITLE), error: 'y'.repeat(MAX_DV_MESSAGE) });
  });

  it.each([
    ['a value that is not an object', 5],
    ['an array', [base()]],
    ['null', null],
    ['an id that is not valid', base({ id: 'bad id!' })],
    ['an id that is not text', base({ id: 5 })],
    ['no ranges', base({ ranges: [] })],
    ['ranges that are not a list', base({ ranges: R })],
    ['a range with an id that is not valid', base({ ranges: [{ ...R, startRowId: '' }] })],
    ['too many ranges', base({ ranges: Array.from({ length: MAX_DV_RANGES_PER_RULE + 1 }, () => R) })],
    ['no type', base({ type: undefined })],
    ['a type the file format does not define', base({ type: 'wholeNumber' })],
    ['an operator the file format does not define', base({ type: 'whole', operator: 'near', formula1: { text: '1' } })],
    ['an operator that is not text', base({ type: 'whole', operator: 7, formula1: { text: '1' } })],
    ['a comparing type without its bound', base({ type: 'whole', formula1: undefined })],
    ['between without its second bound', base({ type: 'decimal', operator: 'between', formula1: { text: '1' } })],
    ['notBetween without its second bound', base({ type: 'decimal', operator: 'notBetween', formula1: { text: '1' } })],
    ['a custom rule without a formula', base({ formula1: undefined })],
    ['a list with neither items nor a formula', base({ type: 'list', formula1: undefined })],
    ['a list with both items and a formula', base({ type: 'list', items: ['a'] })],
    ['items on a type that is not a list', base({ items: ['a'], formula1: undefined, type: 'whole' })],
    ['items that are not valid', base({ type: 'list', items: ['a,b'], formula1: undefined })],
    ['a formula without text', base({ formula1: { ast: { type: 'number', value: 1 } } })],
    ['a formula with empty text', base({ formula1: { text: '' } })],
    ['a formula with text that is not text', base({ formula1: { text: 5 } })],
    ['a formula with text that is too long', base({ formula1: { text: 'x'.repeat(3000) } })],
    ['a second formula that is not valid', base({ type: 'whole', formula1: { text: '1' }, formula2: { text: '' } })],
  ])('is not a rule: %s', (_, value) => {
    expect(sanitizeDvRule(value)).toBeUndefined();
  });

  it('must have the id of its key, and is read when it has', () => {
    expect(sanitizeDvRule(base(), ID(1))).toBeDefined();
    expect(sanitizeDvRule(base(), ID(2))).toBeUndefined();
  });

  it('drops a second formula that its operator does not use, and keeps the text of a formula whose tree is not valid (the rule is then not enforced)', () => {
    expect(sanitizeDvRule(base({ type: 'whole', operator: 'equal', formula1: { text: '1' }, formula2: { text: '2' } }))).not.toHaveProperty('formula2');
    const bad = sanitizeDvRule(base({ formula1: { text: 'A1>0', ast: { type: 'bogus' } } })) as DvRule;
    expect(bad.formula1).toEqual({ text: 'A1>0' });
  });

  it('copies its strings and never keeps what the hostile names of an object are (__proto__, constructor, toString)', () => {
    const hostile = JSON.parse(`{"id":"${ID(1)}","ranges":[{"startRowId":"r1","startColId":"c1","endRowId":"r2","endColId":"c1"}],"type":"custom","formula1":{"text":"A1>0"},"__proto__":{"showErrorMessage":true},"constructor":{"prototype":{"x":1}},"toString":"x"}`);
    const clean = sanitizeDvRule(hostile) as DvRule;
    expect(clean).toEqual({ id: ID(1), ranges: [R], type: 'custom', formula1: { text: 'A1>0' } });
    expect(Object.getPrototypeOf(clean)).toBe(Object.prototype);
    // (an inherited field is not a field)
    const inherited = Object.create({ type: 'custom', formula1: { text: 'A1>0' }, id: ID(1), ranges: [R] });
    expect(sanitizeDvRule(inherited)).toBeUndefined();
    expect(({} as Record<string, unknown>).showErrorMessage).toBeUndefined();
  });
});

describe('the settings of a sheet’s dataValidations element', () => {
  it.each([
    [{ disablePrompts: true, xWindow: 10, yWindow: 20 }, { disablePrompts: true, xWindow: 10, yWindow: 20 }],
    [{ xWindow: 0 }, { xWindow: 0 }],
    [{ disablePrompts: false }, undefined],
    [{ xWindow: -1, yWindow: 1.5 }, undefined],
    [{ xWindow: 4_294_967_296 }, undefined],
    [{ xWindow: '5' }, undefined],
    [{}, undefined],
    [null, undefined],
    [[1], undefined],
    ['x', undefined],
  ])('%j is %j', (given, want) => {
    expect(sanitizeDvSettings(given)).toEqual(want);
  });
});

describe('the rules of a sheet from a list', () => {
  const rule = (n: number, extra: Record<string, unknown> = {}): Record<string, unknown> => base({ id: ID(n), ...extra });

  it('takes the valid rules in order, the first of an id repeated, and nothing for a list that is not one', () => {
    const rules = sanitizeDvRules([rule(1), 5, rule(2, { type: 'nope' }), rule(1, { type: 'none' }), rule(3)]);
    expect(rules?.map((r) => [r.id, r.type])).toEqual([[ID(1), 'custom'], [ID(3), 'custom']]);
    expect(sanitizeDvRules([])).toBeUndefined();
    expect(sanitizeDvRules([5])).toBeUndefined();
    expect(sanitizeDvRules('x')).toBeUndefined();
    expect(sanitizeDvRules(undefined)).toBeUndefined();
  });

  it('is cut at the rules of a sheet and at its ranges in all, by order, and looks at a bounded number of junk entries', () => {
    expect(sanitizeDvRules([rule(1), rule(2), rule(3)], { rules: 2 })?.map((r) => r.id)).toEqual([ID(1), ID(2)]);
    const two = (n: number): Record<string, unknown> => rule(n, { ranges: [R, R] });
    expect(sanitizeDvRules([two(1), two(2), rule(3)], { ranges: 3 })?.map((r) => r.id)).toEqual([ID(1)]);
    expect(sanitizeDvRules(new Array(10 * MAX_DV_RULES_PER_SHEET).fill(5).concat([rule(1)]))).toBeUndefined();
    expect(sanitizeDvRules(Array.from({ length: MAX_DV_RULES_PER_SHEET + 5 }, (_, i) => rule(i + 1)))).toHaveLength(MAX_DV_RULES_PER_SHEET);
  });

  it('numbers the rules of a file with ids that sort in file order, and orders rules by id by code unit', () => {
    expect([dvRuleIdAt(0), dvRuleIdAt(9), dvRuleIdAt(99999)]).toEqual(['v00001', 'v00010', 'v100000']);
    const ids = Array.from({ length: 12 }, (_, i) => dvRuleIdAt(i));
    expect([...ids].reverse().sort((a, b) => compareDvRules({ id: a }, { id: b }))).toEqual(ids);
    expect(compareDvRules({ id: 'a' }, { id: 'a' })).toBe(0);
    expect(compareDvRules({ id: 'a' }, { id: 'b' })).toBe(-1);
    expect(compareDvRules({ id: 'b' }, { id: 'a' })).toBe(1);
    expect(dvRulesOf({ config: {} })).toEqual([]);
    expect(dvRulesOf({ config: { dvRules: [sanitizeDvRule(base()) as DvRule] } })).toHaveLength(1);
  });
});

describe('the formulas of a rule', () => {
  const f = (text: string, ast?: object): { text: string; ast?: never } => ({ text, ...(ast === undefined ? {} : { ast: ast as never }) });
  const rule = { id: ID(1), ranges: [R], type: 'whole', operator: 'between', formula1: f('1', { type: 'number', value: 1 }), formula2: f('2') } as DvRule;

  it('lists them in the order they are written, and maps them, giving the same rule when nothing changed', () => {
    expect(dvFormulasOf(rule).map((x) => x.text)).toEqual(['1', '2']);
    expect(dvFormulasOf({ ...rule, formula2: undefined }).map((x) => x.text)).toEqual(['1']);
    expect(dvFormulasOf({ id: ID(1), ranges: [R], type: 'none' })).toEqual([]);
    expect(mapDvFormulas(rule, (x) => x)).toBe(rule);
    const changed = mapDvFormulas(rule, (x) => ({ ...x, text: `${x.text}!` }));
    expect(changed).not.toBe(rule);
    expect(dvFormulasOf(changed).map((x) => x.text)).toEqual(['1!', '2!']);
    expect(mapDvFormulas({ id: ID(1), ranges: [R], type: 'none' }, () => f('x'))).toMatchObject({ type: 'none' });
    expect(mapDvFormulas({ ...rule, formula2: undefined }, (x) => ({ ...x, text: 'z' })).formula2).toBeUndefined();
    // (only a second formula: a rule the model does not hold, mapped as it is)
    const second = mapDvFormulas({ id: ID(1), ranges: [R], type: 'none', formula2: f('2') } as DvRule, (x) => ({ ...x, text: 'z' }));
    expect(second.formula1).toBeUndefined();
    expect(second.formula2?.text).toBe('z');
  });

  it('maps only the trees (a formula without one is as it is), and a tree it leaves alone is the same rule', () => {
    expect(mapDvTrees(rule, () => undefined)).toBe(rule);
    const tree = { type: 'number', value: 7 } as never;
    const next = mapDvTrees(rule, () => tree);
    expect(next.formula1?.ast).toBe(tree);
    expect(next.formula2).toBe(rule.formula2);
    expect(mapDvTrees(rule, (a) => a)).toBe(rule);
  });
});

describe('where a rule is now, and the caps of a room', () => {
  it('resolves the ranges and the anchor of each rule that has a range left, in the order of the ids, and follows rows inserted and deleted', () => {
    const fx = new DvFixture();
    fx.add('whole', { id: 'v00002', f1: '1', f2: '5', ranges: [[2, 1, 4, 1]] });
    fx.add('list', { id: 'v00001', items: ['a'], ranges: [[0, 0, 1, 0], [6, 0, 7, 0]] });
    fx.checker();
    const where = (): unknown => fx.sheet.getDataValidations().map((r) => [r.rule.id, r.ranges.map((x) => [x.startRow, x.endRow]), r.anchor]);
    expect(where()).toEqual([['v00001', [[0, 1], [6, 7]], { row: 0, col: 0 }], ['v00002', [[2, 4]], { row: 2, col: 1 }]]);
    const same = fx.sheet.getDataValidations();
    expect(fx.sheet.getDataValidations()).toBe(same);
    fx.sheet.insertRows(1, 2);
    expect(where()).toEqual([['v00001', [[0, 3], [8, 9]], { row: 0, col: 0 }], ['v00002', [[4, 6]], { row: 4, col: 1 }]]);
    fx.sheet.deleteRows(4, 3);
    expect(where()).toEqual([['v00001', [[0, 3], [5, 6]], { row: 0, col: 0 }]]);
    expect(fx.sheet.getDvVersion()).not.toBe('');
  });

  it('resolves nothing for a sheet that has none, and a rule with every line deleted is not there', () => {
    const fx = new DvFixture();
    expect(fx.sheet.getDataValidations()).toEqual([]);
    expect(fx.sheet.getDvRules()).toEqual([]);
    expect(resolveDvRules({ getRowIndex: () => undefined, getColIndex: () => undefined }, [sanitizeDvRule(base()) as DvRule])).toEqual([]);
  });

  it('keeps the first rules of the first sheets that fit the room, and counts and names what is left out', () => {
    const rules = (n: number): DvRule[] => Array.from({ length: n }, (_, i) => sanitizeDvRule(base({ id: ID(i + 1) })) as DvRule);
    const cut = capDvForRoom([{ name: 'A', rules: rules(3) }, { name: 'B', rules: rules(4) }, { name: 'C', rules: undefined }, { name: 'D', rules: rules(2) }], 5);
    expect(cut.rules.map((r) => r?.length)).toEqual([3, 2, undefined, undefined]);
    expect(cut.left).toEqual({ count: 4, where: ['B', 'D'] });
    const none = capDvForRoom([{ name: 'A', rules: rules(2) }]);
    expect(none.left).toEqual({ count: 0, where: [] });
    const many = capDvForRoom(Array.from({ length: 9 }, (_, i) => ({ name: `S${i}`, rules: rules(1) })), 0);
    expect(many.left.where).toHaveLength(5);
    expect(many.left.count).toBe(9);
  });
});
