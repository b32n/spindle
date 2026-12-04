import { escapeWildcard, filterNumber, isEvaluableCriteria, parseWildcard } from './filter-criteria';

describe('parseWildcard', () => {
  it.each([
    ['plain', { kind: 'equals', text: 'plain' }],
    ['a*', { kind: 'startsWith', text: 'a' }],
    ['*a', { kind: 'endsWith', text: 'a' }],
    ['*a*', { kind: 'contains', text: 'a' }],
    ['~*a', { kind: 'equals', text: '*a' }],
    ['a~?*', { kind: 'startsWith', text: 'a?' }],
    ['~~', { kind: 'equals', text: '~' }],
    ['', { kind: 'equals', text: '' }],
  ])('%j', (value, expected) => expect(parseWildcard(value)).toEqual(expected));

  it.each(['a?b', '?', '*', '**', 'a*b', '*a*b*', 'a~', '~'])('has no pattern the editor knows for %j', (value) => expect(parseWildcard(value)).toBeUndefined());

  it('is undone by escapeWildcard', () => {
    for (const text of ['a', 'a*b', '?x?', '~', '*~?', 'plain text']) expect(parseWildcard(escapeWildcard(text))).toEqual({ kind: 'equals', text });
    expect(parseWildcard(`*${escapeWildcard('a*')}*`)).toEqual({ kind: 'contains', text: 'a*' });
  });

  it('is linear in the text (no backtracking)', () => {
    const start = Date.now();
    parseWildcard(`${'*'.repeat(100_000)}x`);
    parseWildcard('~'.repeat(100_001));
    parseWildcard('a?'.repeat(100_000));
    expect(Date.now() - start).toBeLessThan(5_000);
  });
});

describe('filterNumber', () => {
  it('reads a finite number', () => {
    expect(filterNumber('4')).toBe(4);
    expect(filterNumber(' -1.5e2 ')).toBe(-150);
  });
  it.each(['', '  ', 'abc', 'Infinity', 'NaN', '1'.repeat(65)])('is not %j', (v) => expect(filterNumber(v)).toBeUndefined());
});

describe('isEvaluableCriteria', () => {
  const custom = (items: Array<[string, string]>, and = false) => ({ kind: 'custom' as const, ...(and ? { and: true as const } : {}), items: items.map(([operator, value]) => ({ operator: operator as never, value })) });

  it('takes a list of values, with blanks, but not date groups', () => {
    expect(isEvaluableCriteria({ kind: 'values', values: ['a'] })).toBe(true);
    expect(isEvaluableCriteria({ kind: 'values', values: [], blank: true })).toBe(true);
    expect(isEvaluableCriteria({ kind: 'values', values: [], dateGroups: [] })).toBe(true);
    expect(isEvaluableCriteria({ kind: 'values', values: [], dateGroups: [{ year: 2023, grouping: 'year' }] })).toBe(false);
  });

  it('takes one comparison: text patterns and numbers', () => {
    expect(isEvaluableCriteria(custom([['equal', 'a']]))).toBe(true);
    expect(isEvaluableCriteria(custom([['equal', '*a*']]))).toBe(true);
    expect(isEvaluableCriteria(custom([['equal', 'a?']]))).toBe(false);
    expect(isEvaluableCriteria(custom([['notEqual', 'a']]))).toBe(true);
    expect(isEvaluableCriteria(custom([['notEqual', '*a*']]))).toBe(true);
    expect(isEvaluableCriteria(custom([['notEqual', 'a*']]))).toBe(false);
    expect(isEvaluableCriteria(custom([['greaterThan', '4']]))).toBe(true);
    expect(isEvaluableCriteria(custom([['lessThanOrEqual', 'x']]))).toBe(false);
    expect(isEvaluableCriteria({ kind: 'custom', items: [] })).toBe(false);
  });

  it('takes two comparisons only as between (>= and <= joined by and)', () => {
    expect(isEvaluableCriteria(custom([['greaterThanOrEqual', '3'], ['lessThanOrEqual', '9']], true))).toBe(true);
    expect(isEvaluableCriteria(custom([['lessThanOrEqual', '9'], ['greaterThanOrEqual', '3']], true))).toBe(true);
    expect(isEvaluableCriteria(custom([['greaterThanOrEqual', '3'], ['lessThanOrEqual', '9']]))).toBe(false);
    expect(isEvaluableCriteria(custom([['greaterThan', '3'], ['lessThan', '9']], true))).toBe(false);
    expect(isEvaluableCriteria(custom([['greaterThanOrEqual', 'a'], ['lessThanOrEqual', '9']], true))).toBe(false);
  });

  it('keeps the other kinds as extras', () => {
    for (const spec of [
      { kind: 'top10', top: true, percent: false, value: 5 },
      { kind: 'dynamic', type: 'today' },
      { kind: 'color', cellColor: true },
      { kind: 'icon', iconSet: '3Arrows', iconId: 0 },
    ] as const)
      expect(isEvaluableCriteria(spec)).toBe(false);
  });
});
