import data from './schema/attributes.json';
import type { SchemaData } from './schema/xsd-attributes';
import {
  DV_ATTRIBUTES,
  DV_COMPARE_TYPES,
  DV_ERROR_STYLES,
  DV_IME_MODES,
  DV_OPERATORS,
  DV_TWO_BOUNDS,
  DV_TYPES,
  MAX_DV_BLOCK_RANGES,
  MAX_DV_MESSAGE,
  MAX_DV_READ_FORMULA,
  MAX_DV_TITLE,
  parseDataValidation,
  parseDvSettings,
} from './dv-values';
import type { XmlElement } from './xml';

// The lists of dv-values.ts are the schema's: they are compared with the allow-list made from it (schema/attributes.json), the one that checks every package the writer makes.

const SCHEMA = data as unknown as SchemaData;
const typeOf = (name: string) => (SCHEMA.types as unknown as Record<string, { a: Record<string, { v: { k: string; e?: string[] } }> }>)[name];
const enumOf = (type: string, attribute: string): string[] => typeOf(type).a[attribute].v.e as string[];

describe('the lists agree with the schema', () => {
  it.each([
    ['type', DV_TYPES],
    ['operator', DV_OPERATORS],
    ['errorStyle', DV_ERROR_STYLES],
    ['imeMode', DV_IME_MODES],
  ] as const)('CT_DataValidation %s has the values of the schema', (attribute, list) => {
    expect([...list].sort()).toEqual([...enumOf('m:CT_DataValidation', attribute)].sort());
  });

  it('knows every attribute of CT_DataValidation, and no other', () => {
    expect([...DV_ATTRIBUTES].sort()).toEqual(Object.keys(typeOf('m:CT_DataValidation').a).sort());
  });

  it('has the comparing types and the two-bound operators inside the schema’s lists, and the limits Excel has', () => {
    for (const t of DV_COMPARE_TYPES) expect(DV_TYPES.has(t)).toBe(true);
    expect([...DV_COMPARE_TYPES].sort()).toEqual(['date', 'decimal', 'textLength', 'time', 'whole']);
    for (const o of DV_TWO_BOUNDS) expect(DV_OPERATORS.has(o)).toBe(true);
    expect([MAX_DV_TITLE, MAX_DV_MESSAGE, MAX_DV_READ_FORMULA, MAX_DV_BLOCK_RANGES]).toEqual([32, 255, 8192, 1024]);
  });

  it('has the attributes of CT_DataValidations', () => {
    expect(Object.keys(typeOf('m:CT_DataValidations').a).sort()).toEqual(['count', 'disablePrompts', 'xWindow', 'yWindow']);
  });
});

/** A `dataValidation` element as the readers make it. */
function el(attrs: Record<string, string>, formulas: Array<[string, string]> = [], extra: XmlElement[] = []): XmlElement {
  const make = (name: string, text = '', a: Record<string, string> = {}): XmlElement => ({ name, ns: 'main', attrs: Object.assign(Object.create(null), a), text, children: [] });
  return { ...make('dataValidation', '', attrs), children: [...formulas.map(([n, t]) => make(n, t)), ...extra] };
}
const ok = (e: XmlElement) => {
  const r = parseDataValidation(e);
  if (r.kind !== 'ok') throw new Error(`not ok: ${r.kind}`);
  return r;
};

describe('a dataValidation', () => {
  it('reads each type with its operator (between when there is none), its bounds and its flags', () => {
    expect(ok(el({ type: 'whole', operator: 'between' }, [['formula1', '1'], ['formula2', '10']])).rule).toEqual({ type: 'whole', operator: 'between', formula1: '1', formula2: '10' });
    expect(ok(el({ type: 'decimal' }, [['formula1', '0'], ['formula2', '1']])).rule).toEqual({ type: 'decimal', operator: 'between', formula1: '0', formula2: '1' });
    expect(ok(el({ type: 'date', operator: 'greaterThan' }, [['formula1', '45292']])).rule).toEqual({ type: 'date', operator: 'greaterThan', formula1: '45292' });
    expect(ok(el({ type: 'time', operator: 'lessThan' }, [['formula1', '0.5']])).rule).toEqual({ type: 'time', operator: 'lessThan', formula1: '0.5' });
    expect(ok(el({ type: 'textLength', operator: 'equal' }, [['formula1', '8']])).rule).toEqual({ type: 'textLength', operator: 'equal', formula1: '8' });
    expect(ok(el({ type: 'list' }, [['formula1', '"Yes,No"']])).rule).toEqual({ type: 'list', formula1: '"Yes,No"' });
    expect(ok(el({ type: 'custom' }, [['formula1', 'ISNUMBER(A1)']])).rule).toEqual({ type: 'custom', formula1: 'ISNUMBER(A1)' });
    expect(ok(el({})).rule).toEqual({ type: 'none' });
    expect(ok(el({ type: 'none' }, [['formula1', 'x']])).rule).toEqual({ type: 'none', formula1: 'x' });
  });

  it('keeps the flags that are on (the file’s showDropDown is hideDropDown), the error style other than stop, the messages and the IME mode', () => {
    const r = ok(
      el({ type: 'list', allowBlank: '1', showDropDown: 'true', showInputMessage: '1', showErrorMessage: 'true', errorStyle: 'warning', errorTitle: 'T', error: 'E', promptTitle: 'PT', prompt: 'P', imeMode: 'off' }, [['formula1', 'A1:A3']])
    ).rule;
    expect(r).toEqual({ type: 'list', formula1: 'A1:A3', allowBlank: true, hideDropDown: true, showInputMessage: true, showErrorMessage: true, errorStyle: 'warning', errorTitle: 'T', error: 'E', promptTitle: 'PT', prompt: 'P', imeMode: 'off' });
    expect(ok(el({ type: 'list', allowBlank: '0', showDropDown: 'false', errorStyle: 'stop', errorTitle: '', imeMode: 'noControl' }, [['formula1', 'A1']])).rule).toEqual({ type: 'list', formula1: 'A1', imeMode: 'noControl' });
  });

  it('drops the second formula and the operator of a type that does not use them', () => {
    expect(ok(el({ type: 'whole', operator: 'equal' }, [['formula1', '1'], ['formula2', '2']])).rule).not.toHaveProperty('formula2');
    expect(ok(el({ type: 'list', operator: 'equal' }, [['formula1', 'A1']])).rule).not.toHaveProperty('operator');
    expect(ok(el({ type: 'custom' }, [['formula1', 'A1'], ['formula2', 'B1']])).rule).not.toHaveProperty('formula2');
  });

  it.each([
    ['a type outside the list', { type: 'wholeNumber' }, [['formula1', '1']]],
    ['an operator outside the list', { type: 'whole', operator: 'near' }, [['formula1', '1']]],
    ['an error style outside the list', { type: 'list', errorStyle: 'loud' }, [['formula1', 'A1']]],
    ['an IME mode outside the list', { type: 'list', imeMode: 'x' }, [['formula1', 'A1']]],
    ['a flag that is not a boolean', { type: 'list', allowBlank: 'yes' }, [['formula1', 'A1']]],
    ['a showDropDown that is not a boolean', { type: 'list', showDropDown: '2' }, [['formula1', 'A1']]],
    ['a showInputMessage that is not a boolean', { type: 'list', showInputMessage: 'x' }, [['formula1', 'A1']]],
    ['a showErrorMessage that is not a boolean', { type: 'list', showErrorMessage: 'x' }, [['formula1', 'A1']]],
    ['a comparing type with no bound', { type: 'whole' }, []],
    ['a list with no source', { type: 'list' }, []],
    ['a custom rule with no formula', { type: 'custom' }, []],
    ['between with one bound', { type: 'decimal', operator: 'between' }, [['formula1', '1']]],
    ['notBetween with one bound', { type: 'decimal', operator: 'notBetween' }, [['formula1', '1']]],
    ['a formula that is empty', { type: 'list' }, [['formula1', '  ']]],
    ['a formula with a character XML cannot hold', { type: 'list' }, [['formula1', 'A1\u0001']]],
    ['a second formula that is empty', { type: 'whole' }, [['formula1', '1'], ['formula2', '']]],
    ['a formula given twice', { type: 'list' }, [['formula1', 'A1'], ['formula1', 'A2']]],
    ['a second formula given twice', { type: 'whole' }, [['formula1', '1'], ['formula2', '2'], ['formula2', '3']]],
  ] as Array<[string, Record<string, string>, Array<[string, string]>]>)('is not valid: %s', (_, attrs, formulas) => {
    expect(parseDataValidation(el(attrs, formulas))).toEqual({ kind: 'unsupported' });
  });

  it('says a formula over the length a formula may have is too long, whichever it is, and reads one at it', () => {
    expect(parseDataValidation(el({ type: 'custom' }, [['formula1', 'x'.repeat(MAX_DV_READ_FORMULA + 1)]]))).toMatchObject({ kind: 'tooLong' });
    expect(parseDataValidation(el({ type: 'whole' }, [['formula1', '1'], ['formula2', 'x'.repeat(MAX_DV_READ_FORMULA + 1)]]))).toMatchObject({ kind: 'tooLong' });
    expect(ok(el({ type: 'custom' }, [['formula1', 'x'.repeat(MAX_DV_READ_FORMULA)]])).rule.formula1).toHaveLength(MAX_DV_READ_FORMULA);
  });

  it('cuts a title or message over Excel’s limits and says so, leaves out one with a character XML cannot hold, and reads the ones at the limit', () => {
    const cut = ok(el({ type: 'none', errorTitle: 'x'.repeat(40), error: 'y'.repeat(300), promptTitle: 'p'.repeat(33), prompt: 'q'.repeat(256) }));
    expect(cut.cut).toBe(true);
    expect(cut.rule).toMatchObject({ errorTitle: 'x'.repeat(MAX_DV_TITLE), error: 'y'.repeat(MAX_DV_MESSAGE), promptTitle: 'p'.repeat(MAX_DV_TITLE), prompt: 'q'.repeat(MAX_DV_MESSAGE) });
    const exact = ok(el({ type: 'none', errorTitle: 'x'.repeat(32), error: 'y'.repeat(255) }));
    expect(exact.cut).toBe(false);
    expect(ok(el({ type: 'none', error: 'bad\u0002' })).rule).not.toHaveProperty('error');
  });

  it('ignores an element of another name and one of another namespace beside its formulas, and never indexes by what the file names', () => {
    const odd: XmlElement = { name: 'formula1', ns: 'x14', attrs: {}, text: '99', children: [] };
    expect(ok(el({ type: 'whole' }, [['formula1', '1'], ['formula2', '2']], [odd])).rule).toMatchObject({ formula1: '1' });
    const hostile = Object.assign(Object.create(null), { type: 'list', __proto__x: '1', constructor: 'x', toString: 'y' }) as Record<string, string>;
    expect(ok(el(hostile, [['formula1', 'A1']])).rule).toEqual({ type: 'list', formula1: 'A1' });
  });
});

describe('the attributes of the dataValidations element', () => {
  it('reads disablePrompts and the two window positions when they are valid', () => {
    expect(parseDvSettings({ disablePrompts: '1', xWindow: '10', yWindow: '20' })).toEqual({ disablePrompts: true, xWindow: 10, yWindow: 20 });
    expect(parseDvSettings({ disablePrompts: 'false', xWindow: '-1', yWindow: '1.5' })).toEqual({});
    expect(parseDvSettings({ xWindow: '4294967295', yWindow: '4294967296' })).toEqual({ xWindow: 4294967295 });
    expect(parseDvSettings({})).toEqual({});
    expect(parseDvSettings({ disablePrompts: 'maybe' })).toEqual({});
  });
});
