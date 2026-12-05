import {
  MAX_FILTER_TEXT,
  MAX_FILTER_VALUES,
  criteriaFromSpec,
  filterToJson,
  hyperlinkText,
  hyperlinkUrl,
  parseHyperlinkInput,
  sameRegion,
  sanitizeColumnFilter,
  sanitizeCriteria,
  sanitizeHyperlink,
  sanitizePlainRegion,
  sanitizeRegion,
  sanitizeSpec,
  specFromCriteria,
} from './filters';
import type { SpreadsheetFilterCriteria } from '@b32nio/spindle-shared/export/xlsx';
import type { ColumnFilter, FilterCriteria } from './types';

const ids = { startRowId: 'r1', startColId: 'c1', endRowId: 'r2', endColId: 'c2' };

/** A small deterministic generator, so the loops below are the same on every run. */
function rng(seed: number): () => number {
  let s = seed;
  return () => {
    s = (s * 1664525 + 1013904223) % 4294967296;
    return s / 4294967296;
  };
}

const ALPHABET = ['a', 'b', 'Z', ' ', '*', '?', '~', '5', '.', '-', 'x'];
function randomText(rand: () => number, max = 6): string {
  let out = '';
  const n = Math.floor(rand() * (max + 1));
  for (let i = 0; i < n; i++) out += ALPHABET[Math.floor(rand() * ALPHABET.length)];
  return out;
}

describe('sanitizeHyperlink', () => {
  it('keeps an allowed address, trimmed, and returns it as a string', () => {
    expect(sanitizeHyperlink('https://example.com/a?b=1')).toBe('https://example.com/a?b=1');
    expect(sanitizeHyperlink('  mailto:a@b.c ')).toBe('mailto:a@b.c');
    expect(sanitizeHyperlink('TEL:+1555')).toBe('TEL:+1555');
    expect(sanitizeHyperlink('http://x')).toBe('http://x');
  });

  it('writes a plain space of a mailto or tel address as %20 (what is shown, followed and written), and refuses one in an http address', () => {
    expect(sanitizeHyperlink('tel:+1 555 1234')).toBe('tel:+1%20555%201234');
    expect(sanitizeHyperlink({ url: 'mailto:a b@c.d', tooltip: 't' })).toEqual({ url: 'mailto:a%20b@c.d', tooltip: 't' });
    expect(sanitizeHyperlink(sanitizeHyperlink('tel:+1 555'))).toBe('tel:+1%20555');
    expect(parseHyperlinkInput('tel:+1 555 1234')).toBe('tel:+1%20555%201234');
    expect(sanitizeHyperlink('https://a b')).toBeUndefined();
    expect(parseHyperlinkInput('https://a b')).toBeUndefined();
    expect(sanitizeHyperlink('tel:+1\u00a0555')).toBeUndefined();
  });

  it('refuses anything that is not an allowed scheme, hidden characters, empty and over-long text', () => {
    for (const bad of ['javascript:alert(1)', 'data:text/html,x', 'file:///etc/passwd', 'vbscript:x', '/relative', 'www.example.com', '', '   ', 'http:', 'java\tscript:x', 'http://a\u0000b', 'http://a\u200bb', 'http://a\u00a0b', 'x'.repeat(5000), `https://${'a'.repeat(2100)}`]) {
      expect(sanitizeHyperlink(bad)).toBeUndefined();
    }
  });

  it('builds an object link from url or location, with a cleaned tooltip, and rebuilds it (nothing is spread)', () => {
    const input = { url: 'https://a.example', tooltip: ' tip ', extra: 1 };
    const out = sanitizeHyperlink(input);
    expect(out).toEqual({ url: 'https://a.example', tooltip: 'tip' });
    expect(out).not.toBe(input);
    expect(sanitizeHyperlink({ url: 'https://a.example' })).toBe('https://a.example');
    expect(sanitizeHyperlink({ url: 'https://a.example', tooltip: '   ' })).toBe('https://a.example');
    expect(sanitizeHyperlink({ location: ' Sheet2!A1 ' })).toEqual({ location: 'Sheet2!A1' });
    expect(sanitizeHyperlink({ location: 'B2', tooltip: 'go' })).toEqual({ location: 'B2', tooltip: 'go' });
    expect(sanitizeHyperlink({ location: 'B2', tooltip: 5 })).toEqual({ location: 'B2' });
    // the tooltip loses invisible characters and is bounded
    expect(sanitizeHyperlink({ location: 'B2', tooltip: 'a\u200bb' })).toEqual({ location: 'B2', tooltip: 'ab' });
    expect((sanitizeHyperlink({ location: 'B2', tooltip: 't'.repeat(1000) }) as { tooltip: string }).tooltip).toHaveLength(255);
  });

  it('an object with a bad url is no link even when it has a good location (the url decides)', () => {
    expect(sanitizeHyperlink({ url: 'javascript:alert(1)', location: 'A1' })).toBeUndefined();
    expect(sanitizeHyperlink({ url: 5, location: 'A1' })).toBeUndefined();
  });

  it('refuses hostile values', () => {
    const hostile: unknown[] = [undefined, null, 5, NaN, true, Symbol('x'), [], ['https://a.example'], {}, { location: 5 }, { location: '' }, { location: 'a'.repeat(400) }, { location: 'A\u0000' }, () => 'https://a.example'];
    for (const h of hostile) expect(sanitizeHyperlink(h)).toBeUndefined();
    expect(sanitizeHyperlink(JSON.parse('{"__proto__":{"url":"https://evil.example"}}'))).toBeUndefined();
    expect(sanitizeHyperlink(JSON.parse('{"constructor":{"url":"https://evil.example"}}'))).toBeUndefined();
    expect(({} as Record<string, unknown>).url).toBeUndefined();
  });
});

describe('hyperlinkUrl, hyperlinkText and parseHyperlinkInput', () => {
  it('hyperlinkUrl gives the address of an external link only', () => {
    expect(hyperlinkUrl(undefined)).toBeUndefined();
    expect(hyperlinkUrl('https://a.example')).toBe('https://a.example');
    expect(hyperlinkUrl({ url: 'https://a.example', tooltip: 't' })).toBe('https://a.example');
    expect(hyperlinkUrl({ location: 'A1' })).toBeUndefined();
  });

  it('hyperlinkText shows an address, or # and the place', () => {
    expect(hyperlinkText(undefined)).toBeUndefined();
    expect(hyperlinkText('mailto:a@b.c')).toBe('mailto:a@b.c');
    expect(hyperlinkText({ url: 'https://a.example' })).toBe('https://a.example');
    expect(hyperlinkText({ location: 'Sheet2!A1' })).toBe('#Sheet2!A1');
  });

  it('parseHyperlinkInput reads # as an internal place and anything else as an address', () => {
    expect(parseHyperlinkInput('#Sheet2!A1')).toEqual({ location: 'Sheet2!A1' });
    expect(parseHyperlinkInput('  #  B3 ')).toEqual({ location: 'B3' });
    expect(parseHyperlinkInput('#')).toBeUndefined();
    expect(parseHyperlinkInput('#   ')).toBeUndefined();
    expect(parseHyperlinkInput('#' + 'x'.repeat(300))).toBeUndefined();
    expect(parseHyperlinkInput('https://a.example')).toBe('https://a.example');
    expect(parseHyperlinkInput(' https://a.example ')).toBe('https://a.example');
    expect(parseHyperlinkInput('javascript:alert(1)')).toBeUndefined();
    expect(parseHyperlinkInput('')).toBeUndefined();
    expect(parseHyperlinkInput('example.com')).toBeUndefined();
  });

  it('the text of a link parses back to the same link', () => {
    for (const link of ['https://a.example/x', 'mailto:a@b.c', { location: 'Sheet2!A1' }, { location: "'It''s'!B2" }] as const) {
      expect(parseHyperlinkInput(hyperlinkText(link) as string)).toEqual(link);
    }
  });
});

describe('sanitizeRegion, sanitizePlainRegion and sameRegion', () => {
  it('rebuilds a region of four ids and keeps incomplete only as true', () => {
    expect(sanitizeRegion(ids)).toEqual(ids);
    expect(sanitizeRegion({ ...ids, incomplete: true })).toEqual({ ...ids, incomplete: true });
    for (const incomplete of [false, 1, 'true', null, {}, []]) expect(sanitizeRegion({ ...ids, incomplete })).toEqual(ids);
    const input = { ...ids, extra: 'x' };
    const out = sanitizeRegion(input);
    expect(out).not.toBe(input);
    expect(out).not.toHaveProperty('extra');
  });

  it('refuses a missing, non-string, empty, long or poisonous id and anything that is not an object', () => {
    for (const key of Object.keys(ids)) {
      for (const bad of [undefined, null, 5, '', 'x'.repeat(65), '__proto__', 'constructor', 'prototype', [], {}]) {
        expect(sanitizeRegion({ ...ids, [key]: bad })).toBeUndefined();
      }
    }
    for (const bad of [undefined, null, 5, 'x', [], [ids], true, Symbol('s')]) expect(sanitizeRegion(bad)).toBeUndefined();
    expect(sanitizeRegion(JSON.parse('{"__proto__":{"startRowId":"a"}}'))).toBeUndefined();
  });

  it('a plain region never carries incomplete', () => {
    expect(sanitizePlainRegion({ ...ids, incomplete: true })).toEqual(ids);
    expect(sanitizePlainRegion(5)).toBeUndefined();
    expect(sanitizePlainRegion({ ...ids, endColId: 3 })).toBeUndefined();
  });

  it('sameRegion compares the four ids', () => {
    expect(sameRegion(ids, { ...ids })).toBe(true);
    for (const key of Object.keys(ids)) expect(sameRegion(ids, { ...ids, [key]: 'other' })).toBe(false);
  });
});

describe('sanitizeSpec', () => {
  it('rebuilds each of the six kinds', () => {
    expect(sanitizeSpec({ kind: 'values', values: ['a', 'b'], blank: true, junk: 1 })).toEqual({ kind: 'values', values: ['a', 'b'], blank: true });
    expect(sanitizeSpec({ kind: 'values', values: [] })).toEqual({ kind: 'values', values: [] });
    expect(sanitizeSpec({ kind: 'values', values: ['a'], blank: 1 })).toEqual({ kind: 'values', values: ['a'] });
    expect(sanitizeSpec({ kind: 'custom', items: [{ operator: 'equal', value: 'x' }] })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'x' }] });
    expect(sanitizeSpec({ kind: 'custom', and: true, items: [{ operator: 'greaterThan', value: '1', z: 1 }, { operator: 'lessThan', value: '9' }] })).toEqual({ kind: 'custom', and: true, items: [{ operator: 'greaterThan', value: '1' }, { operator: 'lessThan', value: '9' }] });
    expect(sanitizeSpec({ kind: 'custom', and: 'yes', items: [{ operator: 'equal', value: 'x' }] })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'x' }] });
    expect(sanitizeSpec({ kind: 'top10', value: 5 })).toEqual({ kind: 'top10', top: true, percent: false, value: 5 });
    expect(sanitizeSpec({ kind: 'top10', value: 10, top: false, percent: true })).toEqual({ kind: 'top10', top: false, percent: true, value: 10 });
    expect(sanitizeSpec({ kind: 'dynamic', type: 'aboveAverage' })).toEqual({ kind: 'dynamic', type: 'aboveAverage' });
    expect(sanitizeSpec({ kind: 'dynamic', type: 'Q1', value: 2, maxValue: 3 })).toEqual({ kind: 'dynamic', type: 'Q1', value: 2, maxValue: 3 });
    expect(sanitizeSpec({ kind: 'dynamic', type: 'Q1', value: NaN, maxValue: Infinity })).toEqual({ kind: 'dynamic', type: 'Q1' });
    expect(sanitizeSpec({ kind: 'color' })).toEqual({ kind: 'color', cellColor: true });
    expect(sanitizeSpec({ kind: 'color', cellColor: false })).toEqual({ kind: 'color', cellColor: false });
    expect(sanitizeSpec({ kind: 'icon', iconSet: '3Arrows', iconId: 2 })).toEqual({ kind: 'icon', iconSet: '3Arrows', iconId: 2 });
    // the "No icon set" filter of [MS-XLSX], and an id any unsigned int (the writer writes only the ids a set has)
    expect(sanitizeSpec({ kind: 'icon', iconSet: 'NoIcons', iconId: 0 })).toEqual({ kind: 'icon', iconSet: 'NoIcons', iconId: 0 });
    expect(sanitizeSpec({ kind: 'icon', iconSet: '3Stars', iconId: 4294967295 })).toEqual({ kind: 'icon', iconSet: '3Stars', iconId: 4294967295 });
  });

  it('refuses a malformed one of each kind', () => {
    const bad: unknown[] = [
      null, 5, 'x', [], {}, { kind: 'nope' }, { kind: '__proto__' }, { kind: 'constructor' }, { kind: 'toString' },
      { kind: 'values' }, { kind: 'values', values: 'a' }, { kind: 'values', values: new Set(['a']) },
      { kind: 'custom', items: [] }, { kind: 'custom', items: 'x' }, { kind: 'custom', items: [null] },
      { kind: 'custom', items: [{ operator: 'bogus', value: 'x' }] }, { kind: 'custom', items: [{ operator: 'equal', value: 5 }] },
      { kind: 'custom', items: [{ operator: 'equal', value: 'x'.repeat(256) }] },
      { kind: 'custom', items: [{ operator: '__proto__', value: 'x' }] },
      { kind: 'custom', items: [{ operator: 'equal', value: 'a' }, { operator: 'equal', value: 'b' }, { operator: 'equal', value: 'c' }] },
      { kind: 'top10', value: 0 }, { kind: 'top10', value: -1 }, { kind: 'top10', value: NaN }, { kind: 'top10', value: '5' },
      { kind: 'dynamic', type: '' }, { kind: 'dynamic', type: 5 }, { kind: 'dynamic', type: 'a b' }, { kind: 'dynamic', type: 'x'.repeat(25) },
      { kind: 'icon', iconSet: 'Arrows', iconId: 1 }, { kind: 'icon', iconSet: '3A', iconId: 4294967296 }, { kind: 'icon', iconSet: '3A', iconId: -1 }, { kind: 'icon', iconSet: 'NoIcon', iconId: 0 }, { kind: 'icon', iconSet: 'NoIcons2', iconId: 0 }, { kind: 'icon', iconSet: 'noIcons', iconId: 0 }, { kind: 'icon', iconSet: '3A', iconId: 1.5 }, { kind: 'icon', iconSet: '3A' },
    ];
    for (const b of bad) expect(sanitizeSpec(b)).toBeUndefined();
  });

  it('keeps the text values of a list only (255 characters at most) and bounds the list', () => {
    const out = sanitizeSpec({ kind: 'values', values: ['a', 5, null, {}, 'b'.repeat(255), 'c'.repeat(256), ['x']] });
    expect(out).toEqual({ kind: 'values', values: ['a', 'b'.repeat(255)] });
    const big = sanitizeSpec({ kind: 'values', values: Array.from({ length: MAX_FILTER_VALUES + 50 }, (_, i) => `v${i}`) }) as { values: string[] };
    expect(big.values).toHaveLength(MAX_FILTER_VALUES);
  });

  it('keeps valid date groups only', () => {
    const spec = sanitizeSpec({
      kind: 'values',
      values: [],
      dateGroups: [
        { year: 2024, grouping: 'year' },
        { year: 2024, month: 2, grouping: 'month', junk: 1 },
        { year: 2024, month: 2, day: 30, hour: 5, grouping: 'hour' },
        { year: 2024, month: 13, grouping: 'month' },
        { year: 2024, grouping: 'month' },
        { year: 0, grouping: 'year' },
        { year: 10000, grouping: 'year' },
        { year: 2024.5, grouping: 'year' },
        { year: 2024, grouping: 'week' },
        { year: 2024, grouping: '__proto__' },
        null,
        5,
        { year: 2024, month: 1, day: 1, hour: 24, grouping: 'hour' },
      ],
    });
    expect(spec).toEqual({
      kind: 'values',
      values: [],
      dateGroups: [
        { year: 2024, grouping: 'year' },
        { year: 2024, month: 2, grouping: 'month' },
        { year: 2024, month: 2, day: 30, hour: 5, grouping: 'hour' },
      ],
    });
    expect(sanitizeSpec({ kind: 'values', values: [], dateGroups: [{ year: 0, grouping: 'year' }] })).toEqual({ kind: 'values', values: [] });
    expect(sanitizeSpec({ kind: 'values', values: [], dateGroups: 'x' })).toEqual({ kind: 'values', values: [] });
  });
});

describe('sanitizeCriteria', () => {
  it('rebuilds every criteria type', () => {
    expect(sanitizeCriteria({ type: 'equals', value: 'a' })).toEqual({ type: 'equals', value: 'a' });
    expect(sanitizeCriteria({ type: 'equals', value: 5 })).toEqual({ type: 'equals', value: 5 });
    expect(sanitizeCriteria({ type: 'notEquals', value: 'a' })).toEqual({ type: 'notEquals', value: 'a' });
    expect(sanitizeCriteria({ type: 'notEquals', value: 0 })).toEqual({ type: 'notEquals', value: 0 });
    for (const type of ['contains', 'notContains', 'startsWith', 'endsWith'] as const) {
      expect(sanitizeCriteria({ type, value: 'ab', junk: 1 })).toEqual({ type, value: 'ab' });
      expect(sanitizeCriteria({ type, value: 5 })).toBeUndefined();
    }
    for (const type of ['greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'] as const) {
      expect(sanitizeCriteria({ type, value: -2.5 })).toEqual({ type, value: -2.5 });
      expect(sanitizeCriteria({ type, value: '5' })).toBeUndefined();
      expect(sanitizeCriteria({ type, value: NaN })).toBeUndefined();
      expect(sanitizeCriteria({ type, value: Infinity })).toBeUndefined();
    }
    expect(sanitizeCriteria({ type: 'between', min: 1, max: 2 })).toEqual({ type: 'between', min: 1, max: 2 });
    expect(sanitizeCriteria({ type: 'between', min: 1 })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'between', min: NaN, max: 2 })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'extra', spec: { kind: 'color' } })).toEqual({ type: 'extra', spec: { kind: 'color', cellColor: true } });
    expect(sanitizeCriteria({ type: 'extra', spec: { kind: 'bogus' } })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'extra' })).toBeUndefined();
  });

  it('bounds text at 255 characters', () => {
    expect(sanitizeCriteria({ type: 'contains', value: 'a'.repeat(MAX_FILTER_TEXT) })).toBeDefined();
    expect(sanitizeCriteria({ type: 'contains', value: 'a'.repeat(MAX_FILTER_TEXT + 1) })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'equals', value: 'a'.repeat(256) })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'equals', value: NaN })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'equals', value: Infinity })).toBeUndefined();
  });

  it('a multi-select takes a Set or an array, keeps texts and finite numbers, and drops the rest', () => {
    const fromArray = sanitizeCriteria({ type: 'custom', values: ['a', 1, '', NaN, Infinity, null, {}, [], 'x'.repeat(256), Symbol('s'), true] }) as { type: 'custom'; values: Set<unknown> };
    expect(fromArray.values).toBeInstanceOf(Set);
    expect([...fromArray.values]).toEqual(['a', 1, '']);
    const fromSet = sanitizeCriteria({ type: 'custom', values: new Set(['a', 2, {} as never]) }) as { values: Set<unknown> };
    expect([...fromSet.values]).toEqual(['a', 2]);
    expect(sanitizeCriteria({ type: 'custom', values: 'abc' })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'custom', values: { 0: 'a', length: 1 } })).toBeUndefined();
    expect(sanitizeCriteria({ type: 'custom' })).toBeUndefined();
    expect([...(sanitizeCriteria({ type: 'custom', values: [] }) as { values: Set<unknown> }).values]).toEqual([]);
  });

  it('bounds a multi-select at MAX_FILTER_VALUES', () => {
    const values = Array.from({ length: MAX_FILTER_VALUES + 100 }, (_, i) => i);
    expect((sanitizeCriteria({ type: 'custom', values }) as { values: Set<unknown> }).values.size).toBe(MAX_FILTER_VALUES);
    expect((sanitizeCriteria({ type: 'custom', values: new Set(values) }) as { values: Set<unknown> }).values.size).toBe(MAX_FILTER_VALUES);
  });

  it('refuses hostile criteria', () => {
    const bad: unknown[] = [undefined, null, 5, 'equals', [], [{ type: 'equals', value: 'a' }], {}, { type: 'nope' }, { type: '__proto__' }, { type: 'constructor' }, { type: 'toString' }, { type: 5 }, { type: Symbol('x'), value: 'a' }];
    for (const b of bad) expect(sanitizeCriteria(b)).toBeUndefined();
    expect(sanitizeCriteria(JSON.parse('{"type":"equals","value":"a","__proto__":{"polluted":true}}'))).toEqual({ type: 'equals', value: 'a' });
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });
});

describe('sanitizeColumnFilter', () => {
  it('rebuilds the column, the type and the criteria', () => {
    const input = { column: 3, type: 'number', criteria: { type: 'greaterThan', value: 5 }, extra: 1 };
    const out = sanitizeColumnFilter(input);
    expect(out).toEqual({ column: 3, type: 'number', criteria: { type: 'greaterThan', value: 5 } });
    expect(out).not.toBe(input);
    expect(sanitizeColumnFilter({ column: 1, type: 'date', criteria: { type: 'equals', value: 'x' } })?.type).toBe('date');
  });

  it('defaults the type to text and a column that is not a column index to 0', () => {
    for (const type of ['bogus', undefined, 5, null, '__proto__']) expect(sanitizeColumnFilter({ column: 1, type, criteria: { type: 'equals', value: 'a' } })?.type).toBe('text');
    for (const column of [-1, 1.5, 16384, NaN, Infinity, '3', null, undefined, {}]) expect(sanitizeColumnFilter({ column, criteria: { type: 'equals', value: 'a' } })?.column).toBe(0);
    expect(sanitizeColumnFilter({ column: 16383, criteria: { type: 'equals', value: 'a' } })?.column).toBe(16383);
    expect(sanitizeColumnFilter({ column: 0, criteria: { type: 'equals', value: 'a' } })?.column).toBe(0);
  });

  it('refuses a filter with no valid criteria and anything that is not an object', () => {
    for (const bad of [undefined, null, 5, 'x', [], {}, { column: 1 }, { column: 1, criteria: { type: 'nope' } }, { column: 1, criteria: [] }, JSON.parse('{"__proto__":{"criteria":{"type":"equals","value":"a"}}}')]) {
      expect(sanitizeColumnFilter(bad)).toBeUndefined();
    }
  });

  it('is read back from the JSON of a filter, a multi-select included', () => {
    const filter: ColumnFilter = { column: 2, type: 'text', criteria: { type: 'custom', values: new Set(['a', 1, '']) } };
    const json = JSON.parse(JSON.stringify(filterToJson(filter)));
    expect(sanitizeColumnFilter(json)).toEqual(filter);
  });
});

describe('filterToJson', () => {
  it('writes the values of a multi-select as an array, never a Set, and leaves the others as they are', () => {
    const custom = filterToJson({ column: 1, type: 'text', criteria: { type: 'custom', values: new Set(['a', 2]) } }) as { criteria: { values: unknown } };
    expect(Array.isArray(custom.criteria.values)).toBe(true);
    expect(custom.criteria.values).toEqual(['a', 2]);
    expect(JSON.parse(JSON.stringify(custom))).toEqual(custom);
    const equals: ColumnFilter = { column: 0, type: 'number', criteria: { type: 'equals', value: 3 } };
    expect(filterToJson(equals)).toEqual(equals);
    const extra: ColumnFilter = { column: 0, type: 'text', criteria: { type: 'extra', spec: { kind: 'color', cellColor: true } } };
    expect(filterToJson(extra)).toEqual(extra);
  });
});

describe('criteriaFromSpec', () => {
  const custom = (operator: string, value: string) => ({ kind: 'custom' as const, items: [{ operator: operator as never, value }] });

  it('reads a list of values: text when any is text, number when all are numbers or blank, with blank as the empty entry', () => {
    expect(criteriaFromSpec({ kind: 'values', values: ['a', 'b'] })).toEqual({ type: 'text', criteria: { type: 'custom', values: new Set(['a', 'b']) } });
    expect(criteriaFromSpec({ kind: 'values', values: ['1', '2.5'] })).toEqual({ type: 'number', criteria: { type: 'custom', values: new Set(['1', '2.5']) } });
    expect(criteriaFromSpec({ kind: 'values', values: ['1'], blank: true })).toEqual({ type: 'number', criteria: { type: 'custom', values: new Set(['1', '']) } });
    expect(criteriaFromSpec({ kind: 'values', values: ['a'], blank: true })).toEqual({ type: 'text', criteria: { type: 'custom', values: new Set(['a', '']) } });
    expect(criteriaFromSpec({ kind: 'values', values: [], blank: true })?.criteria).toEqual({ type: 'custom', values: new Set(['']) });
    expect(criteriaFromSpec({ kind: 'values', values: [] })?.criteria).toEqual({ type: 'custom', values: new Set() });
    expect(criteriaFromSpec({ kind: 'values', values: ['a'], dateGroups: [] })).toBeDefined();
  });

  it('keeps a list with date groups as an extra', () => {
    expect(criteriaFromSpec({ kind: 'values', values: [], dateGroups: [{ year: 2024, grouping: 'year' }] })).toBeUndefined();
  });

  it('reads equal and notEqual: a number is a number, a text a text, the wildcard forms contains, startsWith, endsWith', () => {
    expect(criteriaFromSpec(custom('equal', 'abc'))).toEqual({ type: 'text', criteria: { type: 'equals', value: 'abc' } });
    expect(criteriaFromSpec(custom('equal', '5'))).toEqual({ type: 'number', criteria: { type: 'equals', value: 5 } });
    expect(criteriaFromSpec(custom('equal', ' 5.5 '))).toEqual({ type: 'number', criteria: { type: 'equals', value: 5.5 } });
    expect(criteriaFromSpec(custom('equal', ''))).toEqual({ type: 'text', criteria: { type: 'equals', value: '' } });
    expect(criteriaFromSpec(custom('equal', '~5'))).toEqual({ type: 'number', criteria: { type: 'equals', value: 5 } });
    expect(criteriaFromSpec(custom('notEqual', 'abc'))).toEqual({ type: 'text', criteria: { type: 'notEquals', value: 'abc' } });
    expect(criteriaFromSpec(custom('notEqual', '5'))).toEqual({ type: 'number', criteria: { type: 'notEquals', value: 5 } });
    expect(criteriaFromSpec(custom('equal', '*ab*'))).toEqual({ type: 'text', criteria: { type: 'contains', value: 'ab' } });
    expect(criteriaFromSpec(custom('equal', 'ab*'))).toEqual({ type: 'text', criteria: { type: 'startsWith', value: 'ab' } });
    expect(criteriaFromSpec(custom('equal', '*ab'))).toEqual({ type: 'text', criteria: { type: 'endsWith', value: 'ab' } });
    expect(criteriaFromSpec(custom('notEqual', '*ab*'))).toEqual({ type: 'text', criteria: { type: 'notContains', value: 'ab' } });
    expect(criteriaFromSpec(custom('equal', 'a~*b'))).toEqual({ type: 'text', criteria: { type: 'equals', value: 'a*b' } });
    expect(criteriaFromSpec(custom('equal', '*5*'))).toEqual({ type: 'text', criteria: { type: 'contains', value: '5' } });
  });

  it('reads the ordered comparisons against a number', () => {
    for (const op of ['greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual']) {
      expect(criteriaFromSpec(custom(op, '3'))).toEqual({ type: 'number', criteria: { type: op, value: 3 } });
      expect(criteriaFromSpec(custom(op, '-1.5e2'))).toEqual({ type: 'number', criteria: { type: op, value: -150 } });
      expect(criteriaFromSpec(custom(op, 'abc'))).toBeUndefined();
      expect(criteriaFromSpec(custom(op, ''))).toBeUndefined();
      expect(criteriaFromSpec(custom(op, '  '))).toBeUndefined();
    }
  });

  it('reads two comparisons joined by and as between, in either order', () => {
    const items = [{ operator: 'greaterThanOrEqual' as const, value: '2' }, { operator: 'lessThanOrEqual' as const, value: '8' }];
    expect(criteriaFromSpec({ kind: 'custom', and: true, items })).toEqual({ type: 'number', criteria: { type: 'between', min: 2, max: 8 } });
    expect(criteriaFromSpec({ kind: 'custom', and: true, items: [items[1], items[0]] })).toEqual({ type: 'number', criteria: { type: 'between', min: 2, max: 8 } });
  });

  it('keeps everything else as an extra (undefined)', () => {
    const items = [{ operator: 'greaterThanOrEqual' as const, value: '2' }, { operator: 'lessThanOrEqual' as const, value: '8' }];
    const specs: SpreadsheetFilterCriteria[] = [
      { kind: 'top10' as const, top: true, percent: false, value: 5 },
      { kind: 'dynamic' as const, type: 'aboveAverage' },
      { kind: 'color' as const, cellColor: true },
      { kind: 'icon' as const, iconSet: '3Arrows', iconId: 1 },
      { kind: 'custom' as const, items },
      { kind: 'custom' as const, and: true as const, items: [items[0], items[0]] },
      { kind: 'custom' as const, and: true as const, items: [items[0], { operator: 'lessThanOrEqual' as const, value: 'x' }] },
      { kind: 'custom' as const, and: true as const, items: [{ operator: 'equal' as const, value: 'a' }, { operator: 'equal' as const, value: 'b' }] },
      { kind: 'custom' as const, items: [] },
      custom('equal', 'a?b'),
      custom('equal', 'a*b'),
      custom('equal', '*'),
      custom('equal', '**'),
      custom('equal', 'a~'),
      custom('notEqual', 'ab*'),
      custom('notEqual', '*ab'),
      custom('notEqual', 'a?'),
    ];
    for (const s of specs) expect(criteriaFromSpec(s)).toBeUndefined();
  });
});

describe('specFromCriteria', () => {
  it('writes every criteria type as the file has it', () => {
    expect(specFromCriteria({ type: 'custom', values: new Set(['a', 5, '']) })).toEqual({ kind: 'values', values: ['a', '5'], blank: true });
    expect(specFromCriteria({ type: 'custom', values: new Set(['a']) })).toEqual({ kind: 'values', values: ['a'] });
    expect(specFromCriteria({ type: 'custom', values: new Set() })).toEqual({ kind: 'values', values: [] });
    expect(specFromCriteria({ type: 'equals', value: 'a' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'a' }] });
    expect(specFromCriteria({ type: 'equals', value: 5 })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '5' }] });
    expect(specFromCriteria({ type: 'notEquals', value: 'a' })).toEqual({ kind: 'custom', items: [{ operator: 'notEqual', value: 'a' }] });
    expect(specFromCriteria({ type: 'notEquals', value: 5 })).toEqual({ kind: 'custom', items: [{ operator: 'notEqual', value: '5' }] });
    expect(specFromCriteria({ type: 'contains', value: 'a' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '*a*' }] });
    expect(specFromCriteria({ type: 'notContains', value: 'a' })).toEqual({ kind: 'custom', items: [{ operator: 'notEqual', value: '*a*' }] });
    expect(specFromCriteria({ type: 'startsWith', value: 'a' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'a*' }] });
    expect(specFromCriteria({ type: 'endsWith', value: 'a' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '*a' }] });
    for (const type of ['greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'] as const) {
      expect(specFromCriteria({ type, value: 1.5 })).toEqual({ kind: 'custom', items: [{ operator: type, value: '1.5' }] });
    }
    expect(specFromCriteria({ type: 'between', min: 1, max: 9 })).toEqual({
      kind: 'custom',
      and: true,
      items: [{ operator: 'greaterThanOrEqual', value: '1' }, { operator: 'lessThanOrEqual', value: '9' }],
    });
    const spec = { kind: 'top10' as const, top: true, percent: false, value: 3 };
    expect(specFromCriteria({ type: 'extra', spec })).toBe(spec);
  });

  it('escapes the wildcard characters of a text', () => {
    expect(specFromCriteria({ type: 'equals', value: 'a*b?c~d' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: 'a~*b~?c~~d' }] });
    expect(specFromCriteria({ type: 'contains', value: '*' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '*~**' }] });
    expect(specFromCriteria({ type: 'startsWith', value: '?' })).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '~?*' }] });
  });
});

describe('criteria -> spec -> criteria and spec -> criteria -> spec', () => {
  const textKinds = ['equals', 'notEquals', 'contains', 'notContains', 'startsWith', 'endsWith'] as const;

  it('a text criteria with any wildcard characters survives the trip (text that is not a number)', () => {
    const rand = rng(7);
    let checked = 0;
    for (let i = 0; i < 400; i++) {
      const value = randomText(rand);
      // a value of at least one character that is not a number (equals/notEquals read a number as one), contains-like kinds need text
      for (const type of textKinds) {
        if (value === '' && type !== 'equals' && type !== 'notEquals') continue;
        if ((type === 'equals' || type === 'notEquals') && value.trim() !== '' && Number.isFinite(Number(value.trim()))) continue;
        const criteria = { type, value } as FilterCriteria;
        const spec = specFromCriteria(criteria);
        const back = criteriaFromSpec(spec);
        expect(back?.criteria).toEqual(criteria);
        expect(specFromCriteria(back!.criteria)).toEqual(spec);
        checked++;
      }
    }
    expect(checked).toBeGreaterThan(1000);
  });

  it('a number is read back as the same number, for equals, notEquals and the ordered kinds and between', () => {
    const rand = rng(11);
    const numbers = [0, -0.5, 1, 1e21, 1e-7, 0.1 + 0.2, 123456789.123, -42, Number.MAX_SAFE_INTEGER, Number.MIN_VALUE];
    for (let i = 0; i < 100; i++) numbers.push((rand() - 0.5) * 10 ** Math.floor(rand() * 20));
    for (const n of numbers) {
      for (const type of ['equals', 'notEquals', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'] as const) {
        const criteria = { type, value: n } as FilterCriteria;
        expect(criteriaFromSpec(specFromCriteria(criteria))?.criteria).toEqual(criteria);
      }
      const between: FilterCriteria = { type: 'between', min: n, max: n + 1 };
      expect(criteriaFromSpec(specFromCriteria(between))?.criteria).toEqual(between);
    }
  });

  it('a multi-select of any values trips as strings, with the blank entry kept', () => {
    const rand = rng(3);
    for (let i = 0; i < 100; i++) {
      const values = new Set<string | number>();
      for (let j = 0; j < 5; j++) values.add(rand() < 0.2 ? '' : rand() < 0.4 ? String(Math.floor(rand() * 100)) : `v${randomText(rand)}`.slice(0, 5) + j);
      const spec = specFromCriteria({ type: 'custom', values });
      const back = criteriaFromSpec(spec);
      expect(back?.criteria).toEqual({ type: 'custom', values });
      expect(specFromCriteria(back!.criteria)).toEqual(spec);
    }
  });

  it('spec -> criteria -> spec is stable for evaluable specs', () => {
    const specs = [
      { kind: 'values' as const, values: ['b', 'a'], blank: true as const },
      { kind: 'values' as const, values: ['1', '2'] },
      { kind: 'values' as const, values: [] },
      { kind: 'custom' as const, items: [{ operator: 'equal' as const, value: 'x~*y' }] },
      { kind: 'custom' as const, items: [{ operator: 'equal' as const, value: '5' }] },
      { kind: 'custom' as const, items: [{ operator: 'notEqual' as const, value: '5' }] },
      { kind: 'custom' as const, items: [{ operator: 'equal' as const, value: '*x*' }] },
      { kind: 'custom' as const, items: [{ operator: 'equal' as const, value: 'x*' }] },
      { kind: 'custom' as const, items: [{ operator: 'equal' as const, value: '*x' }] },
      { kind: 'custom' as const, items: [{ operator: 'notEqual' as const, value: '*x*' }] },
      { kind: 'custom' as const, items: [{ operator: 'greaterThan' as const, value: '7' }] },
      { kind: 'custom' as const, items: [{ operator: 'lessThanOrEqual' as const, value: '-7' }] },
      { kind: 'custom' as const, and: true as const, items: [{ operator: 'greaterThanOrEqual' as const, value: '1' }, { operator: 'lessThanOrEqual' as const, value: '2' }] },
    ];
    for (const spec of specs) {
      const mapped = criteriaFromSpec(spec);
      expect(mapped).toBeDefined();
      expect(specFromCriteria(mapped!.criteria)).toEqual(spec);
    }
    // the swapped between comes back in the writer's order
    const swapped = { kind: 'custom' as const, and: true as const, items: [{ operator: 'lessThanOrEqual' as const, value: '2' }, { operator: 'greaterThanOrEqual' as const, value: '1' }] };
    expect(specFromCriteria(criteriaFromSpec(swapped)!.criteria)).toEqual({ ...swapped, items: [swapped.items[1], swapped.items[0]] });
  });

  it('numeric text is the number: equals "5" as a string reads back as the number 5, and the spec is the same', () => {
    const spec = specFromCriteria({ type: 'equals', value: '5' });
    expect(criteriaFromSpec(spec)?.criteria).toEqual({ type: 'equals', value: 5 });
    expect(specFromCriteria(criteriaFromSpec(spec)!.criteria)).toEqual(spec);
  });

  it('contains the empty text is written as ** which the file reader cannot evaluate: it comes back as an extra', () => {
    const spec = specFromCriteria({ type: 'contains', value: '' });
    expect(spec).toEqual({ kind: 'custom', items: [{ operator: 'equal', value: '**' }] });
    expect(criteriaFromSpec(spec)).toBeUndefined();
  });

  it('what the sanitizers accept of a spec, criteriaFromSpec does not throw on (generated specs)', () => {
    const rand = rng(99);
    const ops = ['equal', 'lessThan', 'lessThanOrEqual', 'notEqual', 'greaterThanOrEqual', 'greaterThan'];
    for (let i = 0; i < 500; i++) {
      const n = 1 + Math.floor(rand() * 2);
      const items = Array.from({ length: n }, () => ({ operator: ops[Math.floor(rand() * ops.length)], value: rand() < 0.4 ? String(Math.floor(rand() * 9)) : randomText(rand) }));
      const spec = sanitizeSpec({ kind: 'custom', and: rand() < 0.5, items });
      if (spec) {
        const mapped = criteriaFromSpec(spec);
        if (mapped) expect(() => specFromCriteria(mapped.criteria)).not.toThrow();
      }
    }
  });
});
