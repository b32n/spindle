import {
  CF_ICON_SET_SIZES,
  MAX_CF_FORMULA_CHARS,
  MAX_CF_RANGES_PER_RULE,
  MAX_CF_RANGES_SHEET,
  MAX_CF_RAW,
  MAX_CF_RULES_PER_SHEET,
  MAX_CF_RULES_ROOM,
  MAX_CF_TEXT,
  capCfForRoom,
  MAX_CF_RAW_ROOM,
  cfCornerIds,
  cfFormulasOf,
  cfRuleIdAt,
  cfRulesOf,
  compareCfRules,
  mapCfFormulas,
  mapCfTrees,
  moveCfRowIds,
  resolveCfRanges,
  resolveCfRules,
  sanitizeCfFormat,
  sanitizeCfFormula,
  sanitizeCfRule,
  sanitizeCfRules,
  type CfRule,
} from './conditional-format';
import type { SheetImpl } from './sheet';
import { WorkbookImpl } from './workbook';
import { FORMAT, everyKind, formula } from './test-support/cf-fixtures';
import type { StableFormulaNode } from './formula-parser/stable-ast';

// The rules of a sheet's conditional formats: what is kept of a rule from a peer or a saved document (everything rebuilt, nothing spread), where its ranges are after the lines move, and what edits of its
// formulas and corners do.

function sheetWith(): { wb: WorkbookImpl; sheet: SheetImpl } {
  const wb = new WorkbookImpl('wb', 'WB');
  return { wb, sheet: wb.getSheet() as SheetImpl };
}
const parsed = (json: string): unknown => JSON.parse(json);
const one = (): { rule: CfRule; sheet: SheetImpl; wb: WorkbookImpl } => {
  const { wb, sheet } = sheetWith();
  return { rule: everyKind(wb, sheet)[0], sheet, wb };
};

describe('sanitizeCfRule keeps every kind of rule, rebuilt', () => {
  it('gives back a rule of each kind as it went in, a copy that shares nothing with it', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet);
    expect(rules.map((r) => r.kind)).toEqual(['cellIs', 'cellIs', 'expression', 'expression', 'top10', 'aboveAverage', 'duplicateValues', 'containsText', 'timePeriod', 'colorScale', 'dataBar', 'iconSet', 'opaque']);
    for (const rule of rules) {
      const clean = sanitizeCfRule(JSON.parse(JSON.stringify(rule)), rule.id);
      expect(clean).toEqual(rule);
      expect(clean).not.toBe(rule);
      expect(clean?.ranges).not.toBe(rule.ranges);
    }
  });

  it('lower-cases colours, drops a gte of true and keeps the flags and fields of the kind', () => {
    const { wb, sheet } = sheetWith();
    const base = everyKind(wb, sheet).find((r) => r.kind === 'colorScale') as CfRule;
    const stops = [{ value: { type: 'min', gte: true }, color: '#F8696B' }, { value: { type: 'max', gte: false }, color: '#ABCDEF' }];
    const clean = sanitizeCfRule({ ...base, stops }) as Extract<CfRule, { kind: 'colorScale' }>;
    expect(clean.stops).toEqual([{ value: { type: 'min' }, color: '#f8696b' }, { value: { type: 'max', gte: false }, color: '#abcdef' }]);
  });

  it('keeps a rule with none of the optional fields of its kind, and each of them alone', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet);
    const [above, bar, icons] = [rules[5], rules[10], rules[11]] as [Extract<CfRule, { kind: 'aboveAverage' }>, Extract<CfRule, { kind: 'dataBar' }>, Extract<CfRule, { kind: 'iconSet' }>];
    const bare = (rule: CfRule, ...fields: string[]): CfRule => {
      const copy: Record<string, unknown> = { ...rule };
      for (const f of fields) delete copy[f];
      return copy as unknown as CfRule;
    };
    expect(sanitizeCfRule(bare(above, 'below', 'equalAverage', 'stdDev'))).toEqual(bare(above, 'below', 'equalAverage', 'stdDev'));
    expect(sanitizeCfRule(bare(bar, 'minLength', 'maxLength', 'showValue'))).toEqual(bare(bar, 'minLength', 'maxLength', 'showValue'));
    expect(sanitizeCfRule(bare(bar, 'minLength'))).toEqual(bare(bar, 'minLength'));
    expect(sanitizeCfRule(bare(bar, 'maxLength'))).toEqual(bare(bar, 'maxLength'));
    expect(sanitizeCfRule(bare(icons, 'reverse', 'percent', 'showValue'))).toEqual(bare(icons, 'reverse', 'percent', 'showValue'));
    expect(sanitizeCfRule({ ...icons, showValue: false })).toMatchObject({ showValue: false });
    expect(sanitizeCfRule({ ...icons, showValue: true })).not.toHaveProperty('showValue');
    expect(sanitizeCfRule({ ...icons, iconSet: 3 })).toBeUndefined();
  });

  it('keeps pivot and the link of a data bar or icon set to its Excel 2010 twin, when it is a GUID', () => {
    const { wb, sheet } = sheetWith();
    const [bar, icons] = [everyKind(wb, sheet)[10], everyKind(wb, sheet)[11]];
    const guid = '{E1B1C2D3-0001-4A00-8000-000000000001}';
    expect(sanitizeCfRule({ ...bar, extId: guid, pivot: true })).toMatchObject({ extId: guid, pivot: true });
    expect(sanitizeCfRule({ ...icons, extId: guid })).toMatchObject({ extId: guid });
    expect(sanitizeCfRule({ ...bar, extId: 'not a guid' })).not.toHaveProperty('extId');
    expect(sanitizeCfRule({ ...icons, extId: 5 })).not.toHaveProperty('extId');
    expect(sanitizeCfRule({ ...bar, pivot: 'yes' })).not.toHaveProperty('pivot');
  });

  it('keeps the formula text when the tree is not valid (the rule is then not applied) and refuses a formula with no text', () => {
    const { wb, sheet } = sheetWith();
    const rule = everyKind(wb, sheet)[0] as Extract<CfRule, { kind: 'cellIs' }>;
    const bad = sanitizeCfRule({ ...rule, formulas: [{ text: '7', ast: { type: 'function', functionName: 'EVIL', args: [] } }] }) as Extract<CfRule, { kind: 'cellIs' }>;
    expect(bad.formulas).toEqual([{ text: '7' }]);
    expect(sanitizeCfRule({ ...rule, formulas: [{ ast: rule.formulas[0].ast }] })).toBeUndefined();
    expect(sanitizeCfRule({ ...rule, formulas: [{ text: '' }] })).toBeUndefined();
    expect(sanitizeCfRule({ ...rule, formulas: [{ text: 'x'.repeat(MAX_CF_FORMULA_CHARS + 1) }] })).toBeUndefined();
    expect(sanitizeCfRule({ ...rule, formulas: [{ text: 'x'.repeat(MAX_CF_FORMULA_CHARS) }] })).toBeDefined();
    expect(sanitizeCfFormula(5)).toBeUndefined();
    expect(sanitizeCfFormula({ text: 'A1', ast: { type: 'number', value: Number.NaN } })).toEqual({ text: 'A1' });
  });
});

describe('sanitizeCfRule refuses what is not a rule', () => {
  const { wb, sheet } = sheetWith();
  const rules = everyKind(wb, sheet);
  const byKind = (k: string, n = 0): CfRule => rules.filter((r) => r.kind === k)[n];
  const lacking = (rule: CfRule, field: string): unknown => ({ ...rule, [field]: undefined });

  it('refuses a list with a hole (a sparse array, which `map` and `every` skip), for the formulas of a cell value rule and the thresholds of an icon set', () => {
    const cell = byKind('cellIs', 0) as Extract<CfRule, { kind: 'cellIs' }>;
    expect(sanitizeCfRule({ ...cell, operator: 'between', formulas: new Array(2) }, cell.id)).toBeUndefined();
    const set = byKind('iconSet', 0) as Extract<CfRule, { kind: 'iconSet' }>;
    expect(sanitizeCfRule({ ...set, thresholds: new Array(set.thresholds.length) }, set.id)).toBeUndefined();
    expect(sanitizeCfRule({ ...set }, set.id)).toBeDefined();
  });

  it.each([
    ['null', null],
    ['an array', []],
    ['a string', 'rule'],
    ['a rule without an id', lacking(rules[0], 'id')],
    ['an id that is __proto__', { ...rules[0], id: '__proto__' }],
    ['an id that is constructor', { ...rules[0], id: 'constructor' }],
    ['an id that is prototype', { ...rules[0], id: 'prototype' }],
    ['an id with a slash', { ...rules[0], id: 'a/b' }],
    ['an id that is too long', { ...rules[0], id: 'x'.repeat(33) }],
    ['an id that is a number', { ...rules[0], id: 5 }],
    ['a priority that is not a number', { ...rules[0], priority: '1' }],
    ['a priority that is not whole', { ...rules[0], priority: 1.5 }],
    ['a priority past 32 bits', { ...rules[0], priority: 2_147_483_648 }],
    ['a priority that is NaN', { ...rules[0], priority: Number.NaN }],
    ['no ranges', { ...rules[0], ranges: [] }],
    ['ranges that are not a list', { ...rules[0], ranges: { length: 1 } }],
    ['a range that is not an object', { ...rules[0], ranges: [5] }],
    ['a range with an id that is __proto__', { ...rules[0], ranges: [{ ...rules[0].ranges[0], startRowId: '__proto__' }] }],
    ['a range without a corner', { ...rules[0], ranges: [{ startRowId: 'a', startColId: 'b', endRowId: 'c' }] }],
    ['too many ranges', { ...rules[0], ranges: Array.from({ length: MAX_CF_RANGES_PER_RULE + 1 }, () => rules[0].ranges[0]) }],
    ['a kind that is not one', { ...rules[0], kind: 'script' }],
    ['a kind that is a prototype name', { ...rules[0], kind: 'toString' }],
    ['no kind', lacking(rules[0], 'kind')],
    ['a cellIs with an operator that is not one', { ...rules[0], operator: 'around' }],
    ['a cellIs with an operator that is not text', { ...rules[0], operator: 3 }],
    ['a cellIs with no formulas', { ...rules[0], formulas: [] }],
    ['a cellIs with formulas that are not a list', { ...rules[0], formulas: 'A1' }],
    ['a cellIs between with one formula', { ...byKind('cellIs', 1), formulas: [byKind('cellIs', 1).kind === 'cellIs' ? (byKind('cellIs', 1) as { formulas: unknown[] }).formulas[0] : 0] }],
    ['a cellIs greater than with two formulas', { ...rules[0], formulas: (byKind('cellIs', 1) as { formulas: unknown[] }).formulas }],
    ['an expression without a formula', lacking(byKind('expression'), 'formula')],
    ['an expression with a file type that is not one', { ...byKind('expression'), fileType: 'other' }],
    ['an expression with a file type that is not text', { ...byKind('expression'), fileType: 1 }],
    ['a top 10 without a rank', lacking(byKind('top10'), 'rank')],
    ['a top 10 with rank 0', { ...byKind('top10'), rank: 0 }],
    ['a top 10 with a rank that is not whole', { ...byKind('top10'), rank: 2.5 }],
    ['a top 10 with a rank past 32 bits', { ...byKind('top10'), rank: 4_294_967_296 }],
    ['an above average with a deviation of 0', { ...byKind('aboveAverage'), stdDev: 0 }],
    ['an above average with a deviation that is text', { ...byKind('aboveAverage'), stdDev: '2' }],
    ['a text rule with a match that is not one', { ...byKind('containsText'), match: 'regex' }],
    ['a text rule with an empty text', { ...byKind('containsText'), text: '' }],
    ['a text rule with a text that is too long', { ...byKind('containsText'), text: 'x'.repeat(MAX_CF_TEXT + 1) }],
    ['a text rule with a text that is not text', { ...byKind('containsText'), text: 5 }],
    ['a time period that is not one', { ...byKind('timePeriod'), period: 'forever' }],
    ['a colour scale with one stop', { ...byKind('colorScale'), stops: [(byKind('colorScale') as { stops: unknown[] }).stops[0]] }],
    ['a colour scale with four stops', { ...byKind('colorScale'), stops: [...(byKind('colorScale') as { stops: unknown[] }).stops, (byKind('colorScale') as { stops: unknown[] }).stops[0]] }],
    ['a colour scale with stops that are not a list', { ...byKind('colorScale'), stops: {} }],
    ['a colour scale stop that is not an object', { ...byKind('colorScale'), stops: [1, 2] }],
    ['a colour scale with a colour that is not one', { ...byKind('colorScale'), stops: [{ value: { type: 'min' }, color: 'red' }, { value: { type: 'max' }, color: '#00ff00' }] }],
    ['a colour scale with a colour that is short', { ...byKind('colorScale'), stops: [{ value: { type: 'min' }, color: '#fff' }, { value: { type: 'max' }, color: '#00ff00' }] }],
    ['a colour scale with a threshold that is not one', { ...byKind('colorScale'), stops: [{ value: { type: 'median' }, color: '#ffffff' }, { value: { type: 'max' }, color: '#00ff00' }] }],
    ['a threshold of a number that is NaN', { ...byKind('colorScale'), stops: [{ value: { type: 'num', value: Number.NaN }, color: '#ffffff' }, { value: { type: 'max' }, color: '#00ff00' }] }],
    ['a threshold of a formula without a formula', { ...byKind('colorScale'), stops: [{ value: { type: 'formula' }, color: '#ffffff' }, { value: { type: 'max' }, color: '#00ff00' }] }],
    ['a threshold that is not an object', { ...byKind('colorScale'), stops: [{ value: 5, color: '#ffffff' }, { value: { type: 'max' }, color: '#00ff00' }] }],
    ['a data bar without a colour', lacking(byKind('dataBar'), 'color')],
    ['a data bar without a minimum', lacking(byKind('dataBar'), 'min')],
    ['a data bar with a minimum length of 101', { ...byKind('dataBar'), minLength: 101 }],
    ['a data bar with a maximum length that is negative', { ...byKind('dataBar'), maxLength: -1 }],
    ['an icon set that is not one', { ...byKind('iconSet'), iconSet: '9Moons' }],
    ['an icon set whose name is a prototype member', { ...byKind('iconSet'), iconSet: 'constructor' }],
    ['an icon set with too few thresholds', { ...byKind('iconSet'), thresholds: (byKind('iconSet') as { thresholds: unknown[] }).thresholds.slice(1) }],
    ['an icon set with a threshold that is not one', { ...byKind('iconSet'), thresholds: [{ type: 'x' }, { type: 'min' }, { type: 'max' }] }],
    ['an icon set that is not a list of thresholds', { ...byKind('iconSet'), thresholds: 3 }],
    ['a rule kept as written with no text of it', lacking(byKind('opaque'), 'raw')],
    ['a raw text that is empty', { ...rules[0], raw: '' }],
    ['a raw text that is not text', { ...rules[0], raw: 5 }],
    ['a raw text over the limit', { ...rules[0], raw: 'x'.repeat(MAX_CF_RAW + 1) }],
  ])('%s', (_name, value) => {
    expect(sanitizeCfRule(value)).toBeUndefined();
  });

  it('allows the longest raw text and a rule with the most ranges', () => {
    expect(sanitizeCfRule({ ...rules[0], raw: 'x'.repeat(MAX_CF_RAW) })).toBeDefined();
    expect(sanitizeCfRule({ ...rules[0], ranges: Array.from({ length: MAX_CF_RANGES_PER_RULE }, () => rules[0].ranges[0]) })?.ranges).toHaveLength(MAX_CF_RANGES_PER_RULE);
  });

  it('every icon set of the file format is one, with its number of icons', () => {
    expect([...CF_ICON_SET_SIZES.keys()]).toHaveLength(17);
    const icons = rules.find((r) => r.kind === 'iconSet') as Extract<CfRule, { kind: 'iconSet' }>;
    for (const [name, size] of CF_ICON_SET_SIZES) {
      const thresholds = Array.from({ length: size }, (_, i) => ({ type: 'num', value: i }));
      expect(sanitizeCfRule({ ...icons, iconSet: name, thresholds })).toMatchObject({ iconSet: name });
    }
  });

  it('the key a rule is shared under is its id: a rule under another key is not read', () => {
    expect(sanitizeCfRule(rules[0], rules[0].id)).toBeDefined();
    expect(sanitizeCfRule(rules[0], 'r99999')).toBeUndefined();
  });

  it('never copies __proto__, constructor or toString from a peer, and reads own properties only', () => {
    const peer = parsed(
      `{"kind":"top10","rank":3,"id":"r1","priority":2,"ranges":[{"startRowId":"a","startColId":"b","endRowId":"c","endColId":"d","__proto__":{"x":1}}],"__proto__":{"polluted":true},"constructor":{"x":1},"toString":"x","format":{"bold":true,"__proto__":{"y":1},"constructor":"x"}}`
    );
    const clean = sanitizeCfRule(peer) as CfRule;
    expect(clean).toEqual({ kind: 'top10', rank: 3, id: 'r1', priority: 2, ranges: [{ startRowId: 'a', startColId: 'b', endRowId: 'c', endColId: 'd' }], format: { bold: true } });
    expect(Object.prototype.hasOwnProperty.call(clean, '__proto__')).toBe(false);
    expect(Object.prototype.hasOwnProperty.call(clean, 'constructor')).toBe(false);
    expect(({} as { polluted?: boolean }).polluted).toBeUndefined();
    const inherited = Object.create(rules[0]) as unknown;
    expect(sanitizeCfRule(inherited)).toBeUndefined();
  });

  it('refuses a rule whose own getters throw nothing and whose values are cyclic', () => {
    const loop: Record<string, unknown> = { ...rules[0] };
    loop.format = loop;
    // (a format that is itself: its fields are read once, none is a valid one: the rule has no format)
    expect(sanitizeCfRule(loop)).toMatchObject({ id: rules[0].id });
    expect((sanitizeCfRule(loop) as CfRule).format).toBeUndefined();
  });
});

describe('sanitizeCfFormat is a closed record', () => {
  it('keeps the fields it knows and drops the rest, field by field', () => {
    expect(
      sanitizeCfFormat({
        bold: false,
        italic: true,
        underline: true,
        underlineKind: 'singleAccounting',
        strikethrough: false,
        fontColor: '#ABCDEF',
        backgroundColor: '#000000',
        fillPattern: 'darkGrid',
        patternColor: '#112233',
        borderTop: { style: 'thick', color: '#ffffff' },
        borderRight: { style: 'hair' },
        borderBottom: { style: 'mediumDashDotDot', color: '#010203' },
        borderLeft: { style: 'slantDashDot' },
        numberFormat: '#,##0.00',
        fontFamily: 'Comic Sans',
        __proto__: { x: 1 },
      })
    ).toEqual({
      bold: false,
      italic: true,
      underline: true,
      underlineKind: 'singleAccounting',
      strikethrough: false,
      fontColor: '#abcdef',
      backgroundColor: '#000000',
      fillPattern: 'darkGrid',
      patternColor: '#112233',
      borderTop: { style: 'thick', color: '#ffffff' },
      borderRight: { style: 'hair' },
      borderBottom: { style: 'mediumDashDotDot', color: '#010203' },
      borderLeft: { style: 'slantDashDot' },
      numberFormat: '#,##0.00',
    });
  });

  it('leaves out a field with a bad value and the others stay; nothing set is no format', () => {
    expect(sanitizeCfFormat({ bold: 'yes', italic: 1, underlineKind: 'wavy', fontColor: 'red', fillPattern: 'solid', backgroundColor: '#12345', numberFormat: '', borderTop: { style: 'none' }, borderLeft: { style: 'thin', color: 'blue' }, borderRight: 5, bottom: {} })).toBeUndefined();
    expect(sanitizeCfFormat({ bold: true, fontColor: 'red', numberFormat: 'x'.repeat(MAX_CF_TEXT + 1) })).toEqual({ bold: true });
    expect(sanitizeCfFormat({ numberFormat: 'x'.repeat(MAX_CF_TEXT) })).toBeDefined();
    expect(sanitizeCfFormat(null)).toBeUndefined();
    expect(sanitizeCfFormat([])).toBeUndefined();
    expect(sanitizeCfFormat({})).toBeUndefined();
    expect(FORMAT).toEqual(sanitizeCfFormat(FORMAT));
  });

  it('a rule keeps its format, rebuilt, and a rule with no valid format has none', () => {
    const { rule } = one();
    expect(sanitizeCfRule({ ...rule, format: { bold: true, junk: 1 } })?.format).toEqual({ bold: true });
    expect(sanitizeCfRule({ ...rule, format: { junk: 1 } })).not.toHaveProperty('format');
    expect(sanitizeCfRule({ ...rule, format: 'bold' })).not.toHaveProperty('format');
  });
});

describe('sanitizeCfRules', () => {
  const { wb, sheet } = sheetWith();
  const base = everyKind(wb, sheet)[4];
  const make = (n: number, ranges = 1): CfRule[] => Array.from({ length: n }, (_, i) => ({ ...base, id: cfRuleIdAt(i), ranges: Array.from({ length: ranges }, () => base.ranges[0]) }));

  it('is the list of the valid rules, ids unique (the first wins), in order, undefined for none', () => {
    const list = [make(1)[0], { nonsense: true }, { ...make(1)[0], priority: 9 }, ...make(3).slice(1)];
    const clean = sanitizeCfRules(list) as CfRule[];
    expect(clean.map((r) => [r.id, r.priority])).toEqual([['r00001', base.priority], ['r00002', base.priority], ['r00003', base.priority]]);
    expect(sanitizeCfRules([])).toBeUndefined();
    expect(sanitizeCfRules([5, null])).toBeUndefined();
    expect(sanitizeCfRules('rules')).toBeUndefined();
    expect(sanitizeCfRules(undefined)).toBeUndefined();
  });

  it('holds at most the rules of a sheet, and at most the ranges of a sheet, the first rule that does not fit ends the list', () => {
    expect(sanitizeCfRules(make(MAX_CF_RULES_PER_SHEET + 5))).toHaveLength(MAX_CF_RULES_PER_SHEET);
    expect(sanitizeCfRules(make(10), { rules: 4 })).toHaveLength(4);
    expect(sanitizeCfRules(make(10, 3), { ranges: 10 })).toHaveLength(3);
    // (the rule with too many ranges ends the list: a later one that would fit is not read, so the cut is the same for every peer)
    const list = [...make(2, 2), { ...make(1)[0], id: 'big', ranges: Array.from({ length: 5 }, () => base.ranges[0]) }, { ...make(1)[0], id: 'small' }];
    expect(sanitizeCfRules(list, { ranges: 6 })?.map((r) => r.id)).toEqual(['r00001', 'r00002']);
    expect(MAX_CF_RANGES_SHEET).toBe(50_000);
  });

  it('looks at a bounded number of entries: a list of junk costs a bounded look and gives none', () => {
    let reads = 0;
    const junk = new Proxy([] as unknown[], {
      get(target, key) {
        if (key === 'length') return 10_000_000;
        if (typeof key === 'string' && /^\d+$/.test(key)) reads++;
        return Reflect.get(target, key);
      },
    });
    expect(sanitizeCfRules(junk, { rules: 10 })).toBeUndefined();
    expect(reads).toBe(20);
  });
});

describe('helpers', () => {
  it('cfRulesOf is the rules of a sheet or none', () => {
    const { wb, sheet } = sheetWith();
    expect(cfRulesOf(sheet)).toEqual([]);
    const rules = everyKind(wb, sheet);
    sheet.setConditionalFormats(rules);
    expect(cfRulesOf(sheet)).toEqual(rules);
    expect(cfRulesOf({ config: {} })).toEqual([]);
  });

  it('rules apply in the order of priority, then id by code unit (never by locale)', () => {
    const rule = (id: string, priority: number) => ({ id, priority });
    expect([rule('b', 2), rule('a', 2), rule('c', 1), rule('B', 2), rule('a', 2)].sort(compareCfRules).map((r) => r.id + r.priority)).toEqual(['c1', 'B2', 'a2', 'a2', 'b2']);
    expect(compareCfRules(rule('a', 1), rule('a', 1))).toBe(0);
    expect(compareCfRules(rule('b', 1), rule('a', 1))).toBe(1);
    expect(compareCfRules(rule('a', 1), rule('b', 1))).toBe(-1);
    expect(compareCfRules(rule('a', -5), rule('a', 3))).toBeLessThan(0);
  });

  it('the id of the rule at an index is zero padded, so the keys sort in the order of the file', () => {
    expect([cfRuleIdAt(0), cfRuleIdAt(9), cfRuleIdAt(4999), cfRuleIdAt(19999)]).toEqual(['r00001', 'r00010', 'r05000', 'r20000']);
    const ids = Array.from({ length: 120 }, (_, i) => cfRuleIdAt(i));
    expect([...ids].sort()).toEqual(ids);
  });

  it('cfFormulasOf lists the formulas of every kind that has them, in order', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet);
    expect(rules.map((r) => cfFormulasOf(r).map((f) => f.text))).toEqual([['7'], ['B1', '$B$2+1'], ['MOD(A1,2)=0'], ['ISBLANK(A1)'], [], [], [], [], [], [], ['B1'], [], []]);
    const scale = rules[9] as Extract<CfRule, { kind: 'colorScale' }>;
    const withFormulas = { ...scale, stops: scale.stops.map((s) => ({ ...s, value: { type: 'formula' as const, formula: formula(wb, sheet, 'C1') } })) };
    expect(cfFormulasOf(withFormulas)).toHaveLength(3);
    const icons = rules[11] as Extract<CfRule, { kind: 'iconSet' }>;
    expect(cfFormulasOf({ ...icons, thresholds: icons.thresholds.map(() => ({ type: 'formula' as const, formula: formula(wb, sheet, 'C1') })) })).toHaveLength(3);
  });

  it('mapCfFormulas gives the same rule when nothing changes and a new one when a formula does, for every kind that has formulas', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet);
    const scale = rules[9] as Extract<CfRule, { kind: 'colorScale' }>;
    const icons = rules[11] as Extract<CfRule, { kind: 'iconSet' }>;
    const withFormulas: CfRule[] = [
      ...rules,
      { ...scale, id: 'cs', stops: scale.stops.map((s) => ({ ...s, value: { type: 'formula' as const, formula: formula(wb, sheet, 'C1') } })) },
      { ...icons, id: 'is', thresholds: icons.thresholds.map(() => ({ type: 'formula' as const, formula: formula(wb, sheet, 'C1') })) },
    ];
    for (const rule of withFormulas) {
      expect(mapCfFormulas(rule, (f) => f)).toBe(rule);
      const changed = mapCfFormulas(rule, (f) => ({ ...f, text: `${f.text}!` }));
      if (cfFormulasOf(rule).length === 0) expect(changed).toBe(rule);
      else {
        expect(changed).not.toBe(rule);
        expect(cfFormulasOf(changed).map((f) => f.text)).toEqual(cfFormulasOf(rule).map((f) => `${f.text}!`));
        // (the rule it came from is not touched)
        expect(cfFormulasOf(rule).map((f) => f.text).join('')).not.toContain('!');
      }
    }
  });

  it('mapCfTrees hands each tree over and keeps the rule when none is replaced (no tree is no change)', () => {
    const { wb, sheet } = sheetWith();
    const [cellIs, , expr] = everyKind(wb, sheet);
    expect(mapCfTrees(cellIs, () => undefined)).toBe(cellIs);
    const same = (ast: StableFormulaNode): StableFormulaNode => ast;
    expect(mapCfTrees(cellIs, same)).toBe(cellIs);
    const swapped = mapCfTrees(expr, () => ({ type: 'number', value: 1 }));
    expect(swapped).not.toBe(expr);
    expect(cfFormulasOf(swapped)[0].ast).toEqual({ type: 'number', value: 1 });
    // a formula with no tree is passed over
    const textOnly = { ...cellIs, formulas: [{ text: 'FOO(' }] } as CfRule;
    let calls = 0;
    expect(mapCfTrees(textOnly, () => (calls++, undefined))).toBe(textOnly);
    expect(calls).toBe(0);
  });

  it('cfCornerIds collects the ids of both corners of every range on one axis', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet, [{ startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c2' }, { startRowId: 'r3', startColId: 'c3', endRowId: 'r4', endColId: 'c4' }]).slice(0, 2);
    const rows = new Set<string>();
    cfCornerIds(rules, 'row', rows);
    expect([...rows].sort()).toEqual(['r1', 'r2', 'r3', 'r4']);
    const cols = new Set<string>();
    cfCornerIds(rules, 'col', cols);
    expect([...cols].sort()).toEqual(['c1', 'c2', 'c3', 'c4']);
  });

  it('moveCfRowIds replaces the row ids of corners a sort exchanged, and gives the same list when none is', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet).slice(0, 3);
    const [start, end] = [rules[0].ranges[0].startRowId, rules[0].ranges[0].endRowId];
    expect(moveCfRowIds(rules, new Map())).toBe(rules);
    expect(moveCfRowIds(rules, new Map([['nothing', 'else']]))).toBe(rules);
    const moved = moveCfRowIds(rules, new Map([[start, 'NEW']]));
    expect(moved).not.toBe(rules);
    expect(moved.map((r) => r.ranges[0].startRowId)).toEqual(['NEW', 'NEW', 'NEW']);
    expect(moved[0].ranges[0].endRowId).toBe(end);
    // a corner that is the end is replaced too; a rule that has neither is the same object
    const other = { ...rules[0], id: 'o', ranges: [{ startRowId: 'x', startColId: 'y', endRowId: 'z', endColId: 'w' }] };
    const both = moveCfRowIds([rules[0], other], new Map([[end, 'END']]));
    expect(both[0].ranges[0].endRowId).toBe('END');
    expect(both[1]).toBe(other);
    // (the rules it was given are not touched)
    expect(rules[0].ranges[0].startRowId).toBe(start);
  });

  it('capCfForRoom takes the first rules of the first sheets and counts what is left out, by sheet', () => {
    const { wb, sheet } = sheetWith();
    const rules = everyKind(wb, sheet);
    const sheets = [{ name: 'A', rules: rules.slice(0, 5) }, { name: 'B', rules: undefined }, { name: 'C', rules: rules.slice(0, 4) }, { name: 'D', rules: rules.slice(0, 2) }];
    const { rules: out, left } = capCfForRoom(sheets, 7);
    expect(out.map((r) => r?.length)).toEqual([5, undefined, 2, undefined]);
    expect(left).toEqual({ count: 4, where: ['C', 'D'] });
    expect(capCfForRoom(sheets).left).toEqual({ count: 0, where: [] });
    expect(capCfForRoom(sheets, 0).rules).toEqual([undefined, undefined, undefined, undefined]);
    expect(MAX_CF_RULES_ROOM).toBe(20_000);
    // more sheets than the list holds: only the first five are named
    const many = Array.from({ length: 9 }, (_, i) => ({ name: `S${i}`, rules: rules.slice(0, 1) }));
    expect(capCfForRoom(many, 0).left.where).toEqual(['S0', 'S1', 'S2', 'S3', 'S4']);
  });

  it('capCfForRoom also holds the kept original text of the rules to its cap: the first rule of a sheet that does not fit ends that sheet\'s list, the next sheet goes on with what is left', () => {
    const { wb, sheet } = sheetWith();
    const [base] = everyKind(wb, sheet);
    const withRaw = (n: number, id: string): CfRule => ({ ...base, id, raw: 'x'.repeat(n) });
    const sheets = [
      { name: 'A', rules: [withRaw(4, 'a1'), withRaw(4, 'a2'), withRaw(1, 'a3')] },
      { name: 'B', rules: [withRaw(2, 'b1'), withRaw(5, 'b2')] },
      { name: 'C', rules: [{ ...base, id: 'c1' }, withRaw(1, 'c2')] },
    ];
    const { rules, left } = capCfForRoom(sheets, 100, 10);
    // (A: 4 + 4 fit, the third would be 9 chars: it fits too (9 <= 10); B: 2 fits (11 > 10 does not), so B has none; C: the rule with no raw text fits, the one of 1 character is the 10th)
    expect(rules.map((r) => r?.map((x) => x.id))).toEqual([['a1', 'a2', 'a3'], undefined, ['c1', 'c2']]);
    expect(left).toEqual({ count: 2, where: ['B'] });
    expect(MAX_CF_RAW_ROOM).toBe(8 * 1024 * 1024);
    // (the default cap)
    expect(capCfForRoom(sheets).left.count).toBe(0);
  });
});

describe('where the ranges of a rule are now', () => {
  const lines = (rows: Record<string, number>, cols: Record<string, number>, heirs?: Map<string, { a?: string[]; b?: string[] }>) => ({
    getRowIndex: (id: string) => rows[id],
    getColIndex: (id: string) => cols[id],
    ...(heirs ? { keptHeirs: heirs } : {}),
  });
  const range = { startRowId: 'r1', startColId: 'c1', endRowId: 'r3', endColId: 'c2' };

  it('is the numbers of the corners in the order maps', () => {
    expect(resolveCfRanges({ ranges: [range] }, lines({ r1: 2, r3: 6 }, { c1: 0, c2: 4 }))).toEqual([{ startRow: 2, startCol: 0, endRow: 6, endCol: 4 }]);
  });

  it('a corner whose line was deleted is the first heir that stays: the top and left corners move on, the bottom and right ones back', () => {
    const heirs = new Map([
      ['r:r1', { a: ['x1', 'x2'], b: ['w1'] }],
      ['r:r3', { a: ['x1'], b: ['w1', 'w2'] }],
      ['c:c1', { a: ['y1'] }],
      ['c:c2', { b: ['y0'] }],
    ]);
    // r1 is gone: its heir after is x1 (row 4); r3 is gone: its heir before is w1 (row 3); c1 is gone: y1 (col 2); c2 is gone: y0 (col 1)
    expect(resolveCfRanges({ ranges: [range] }, lines({ x1: 4, w1: 6 }, { y1: 2, y0: 3 }, heirs))).toEqual([{ startRow: 4, startCol: 2, endRow: 6, endCol: 3 }]);
  });

  it('a range whose lines are all deleted is gone (the corners crossed), as is one with a corner that is nowhere', () => {
    const heirs = new Map([['r:r1', { a: ['x1'] }], ['r:r3', { b: ['w1'] }]]);
    // x1 (after r1) is row 5, w1 (before r3) is row 2: the rows between were deleted
    expect(resolveCfRanges({ ranges: [range] }, lines({ x1: 5, w1: 2 }, { c1: 0, c2: 1 }, heirs))).toEqual([]);
    // the columns cross
    expect(resolveCfRanges({ ranges: [range] }, lines({ r1: 0, r3: 4 }, { c1: 5, c2: 2 }))).toEqual([]);
    // no heirs: nowhere
    expect(resolveCfRanges({ ranges: [range] }, lines({ r1: 0 }, { c1: 0, c2: 1 }))).toEqual([]);
    expect(resolveCfRanges({ ranges: [range] }, lines({ r1: 0, r3: 1 }, { c2: 1 }))).toEqual([]);
    expect(resolveCfRanges({ ranges: [range] }, lines({ r1: 0, r3: 1 }, { c1: 0 }))).toEqual([]);
    expect(resolveCfRanges({ ranges: [range] }, lines({ r3: 1 }, { c1: 0, c2: 1 }))).toEqual([]);
  });

  it('keeps the ranges that survive of a rule with several, and a single cell is a range', () => {
    const two = [range, { startRowId: 'r9', startColId: 'c9', endRowId: 'r9', endColId: 'c9' }];
    expect(resolveCfRanges({ ranges: two }, lines({ r1: 1, r3: 2, r9: 7 }, { c1: 0, c2: 1, c9: 3 }))).toHaveLength(2);
    expect(resolveCfRanges({ ranges: two }, lines({ r1: 1, r3: 2 }, { c1: 0, c2: 1 }))).toEqual([{ startRow: 1, startCol: 0, endRow: 2, endCol: 1 }]);
  });

  it('resolveCfRules gives the rules that have a range left, in order', () => {
    const rules = [{ id: 'a', ranges: [range] }, { id: 'b', ranges: [{ ...range, startRowId: 'gone' }] }] as unknown as CfRule[];
    expect(resolveCfRules(lines({ r1: 0, r3: 1 }, { c1: 0, c2: 1 }), rules).map((r) => r.rule.id)).toEqual(['a']);
    expect(resolveCfRules(lines({}, {}), rules)).toEqual([]);
  });
});
