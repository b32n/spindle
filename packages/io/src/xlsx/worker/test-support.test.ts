import { canonicalText, canonicalInto, digestOf, wireProblem } from './test-support';

// The test helpers are shipped source and checked like the rest: every type the canonical form tags, and every way a message can differ from its clone.

describe('canonicalInto and canonicalText', () => {
  it('tags every type, so two values of different types never read the same', () => {
    expect(canonicalText(undefined)).toBe('u;');
    expect(canonicalText(null)).toBe('n;');
    expect(canonicalText('ab')).toBe('s2:ab;');
    expect(canonicalText(1.5)).toBe('d1.5;');
    expect(canonicalText(-0)).toBe('n-0;');
    expect(canonicalText(true)).toBe('t;');
    expect(canonicalText(false)).toBe('f;');
    expect(canonicalText(10n)).toBe('i10;');
    expect(canonicalText([1, 'a'])).toBe('A2[d1;s1:a;]');
    expect(canonicalText(new Map([['k', 1]]))).toBe('M1{s1:k;d1;}');
    expect(canonicalText(new Set([1, 2]))).toBe('S2{d1;d2;}');
    expect(canonicalText(new Uint8Array([1, 2]))).toBe('B2:AQI=;');
    expect(canonicalText(new Date(5))).toBe('D5;');
    expect(canonicalText({ b: 1, a: undefined })).toBe('O2{k1:bd1;k1:au;}');
  });

  it('refuses what is not a value: a function and a symbol', () => {
    expect(() => canonicalText(() => 1)).toThrow('not a plain value: function');
    expect(() => canonicalText(Symbol('x'))).toThrow('not a plain value: symbol');
  });

  it('feeds the pieces to the writer as it goes', () => {
    const pieces: string[] = [];
    canonicalInto([1], (p) => pieces.push(p));
    expect(pieces).toEqual(['A1[', 'd1;', ']']);
  });

  it('digests the key order and the map order', () => {
    expect(digestOf({ a: 1, b: 2 })).not.toBe(digestOf({ b: 2, a: 1 }));
    expect(digestOf(new Map([[1, 1], [2, 2]]))).not.toBe(digestOf(new Map([[2, 2], [1, 1]])));
    expect(digestOf({ a: 1 })).toBe(digestOf({ a: 1 }));
  });
});

describe('wireProblem', () => {
  it('finds nothing in what structured clone carries as itself', () => {
    const shared = { x: 1 };
    const value = { n: null, s: 's', b: 1n, u: undefined, list: [1, shared, shared], map: new Map([['k', { v: 2 }]]), set: new Set([1]), bytes: new Uint8Array(2), date: new Date(0), bare: Object.create(null) };
    expect(wireProblem(value)).toBeUndefined();
  });

  it('names the path of a function, a symbol, an instance and a cycle', () => {
    expect(wireProblem({ f: () => 1 })).toBe('$.f is a function');
    expect(wireProblem([Symbol('s')])).toBe('$[0] is a symbol');
    class Thing {}
    expect(wireProblem({ t: new Thing() })).toBe('$.t is an instance of Thing');
    const cycle: Record<string, unknown> = {};
    cycle.self = cycle;
    expect(wireProblem(cycle)).toBe('$.self is a cycle or a shared object');
  });

  it('looks inside arrays, map keys and values, and sets', () => {
    expect(wireProblem([1, [() => 1]])).toBe('$[1][0] is a function');
    expect(wireProblem(new Map([[() => 1, 1]]))).toBe('$<key 0> is a function');
    expect(wireProblem(new Map([['k', () => 1]]))).toBe('$<k> is a function');
    expect(wireProblem(new Set([1, () => 1]))).toBe('$<1> is a function');
  });
});
