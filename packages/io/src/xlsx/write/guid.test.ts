import { guid, isGuid } from './guid';

// The GUID made from a text (S14): the same one every time, shaped as a version 4 GUID.

describe('guid', () => {
  it('is the same GUID for the same seed, and one a reader of the form accepts', () => {
    expect(guid('thread-1')).toBe(guid('thread-1'));
    expect(isGuid(guid('thread-1'))).toBe(true);
  });
  it('has the braces, the groups of 8-4-4-4-12 upper-case hex digits, version 4 and a variant of 8 to B', () => {
    const seeds = ['', 'a', 'thread-1', 'person:Ada', 'x'.repeat(10_000), '__proto__', 'constructor', 'toString', '😀', '\uD800', '\u0000', ...Array.from({ length: 500 }, (_, i) => `seed ${i}`)];
    for (const seed of seeds) {
      const g = guid(seed);
      expect(g).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/);
      expect(g).toHaveLength(38);
    }
  });
  it('differs for different seeds (500 seeds, 500 GUIDs), and for seeds that differ by one character or only by case', () => {
    const all = new Set(Array.from({ length: 500 }, (_, i) => guid(`seed ${i}`)));
    expect(all.size).toBe(500);
    expect(guid('a')).not.toBe(guid('b'));
    expect(guid('a')).not.toBe(guid('A'));
    expect(guid('ab')).not.toBe(guid('ba'));
    expect(guid('')).not.toBe(guid('\u0000'));
  });
  it('does not depend on anything but the seed (no clock, no random): two calls a second apart agree', () => {
    jest.useFakeTimers();
    try {
      jest.setSystemTime(new Date('2020-01-01T00:00:00Z'));
      const first = guid('stable');
      jest.setSystemTime(new Date('2030-06-06T06:06:06Z'));
      expect(guid('stable')).toBe(first);
    } finally {
      jest.useRealTimers();
    }
  });
  it('takes every code unit of a long seed into account (the last one too)', () => {
    const base = 'x'.repeat(5000);
    expect(guid(`${base}a`)).not.toBe(guid(`${base}b`));
    expect(guid(`a${base}`)).not.toBe(guid(`b${base}`));
  });
  it('has a fixed value for a fixed seed (the ids of a package never change from one version to the next)', () => {
    expect(guid('thread-1')).toBe('{12ADC785-FFF7-4466-9C6A-D435E6AA79AE}');
    expect(guid('person')).toBe('{7ACC41B2-C7CF-46E1-B10D-A9080D4D6788}');
    expect(guid('')).toBe('{17ED628F-AF0C-4474-B008-F6E4D0488EC4}');
  });
});

describe('isGuid', () => {
  it('accepts a GUID in braces in either case', () => {
    expect(isGuid('{00000000-0000-0000-0000-000000000000}')).toBe(true);
    expect(isGuid('{abcdefAB-CDEF-0123-4567-89abcdefABCD}')).toBe(true);
  });
  it('refuses text that is not one', () => {
    for (const text of [
      '', '00000000-0000-0000-0000-000000000000', '{00000000-0000-0000-0000-00000000000}', '{00000000-0000-0000-0000-0000000000000}',
      '{0000000-00000-0000-0000-000000000000}', '{0000000G-0000-0000-0000-000000000000}', ' {00000000-0000-0000-0000-000000000000}',
      '{00000000-0000-0000-0000-000000000000} ', '{00000000-0000-0000-0000-000000000000}\n', '{00000000000000000000000000000000}',
    ]) expect(isGuid(text)).toBe(false);
  });
  it('refuses what is not text', () => {
    for (const value of [undefined, null, 0, 1n, {}, [], ['{00000000-0000-0000-0000-000000000000}'], true, Symbol('x'), () => '']) expect(isGuid(value)).toBe(false);
  });
});
