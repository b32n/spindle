import { fileSheetNames, foldSheetName, SHEET_NAME_MAX, withSuffix } from './sheet-names';

// The names the file format allows for a sheet, for the editor, the reader and the writer alike: forbidden characters, the length, the reserved name,
// and names that meet without regard to case (in the upper-casing of Excel, and in the lower-casing of the readers that fold the other way).

const names = (...given: unknown[]): string[] => fileSheetNames(given).names;

describe('fileSheetNames', () => {
  it('leaves a name that is fine as it is and tells nothing about it', () => {
    const out = fileSheetNames(['Sheet1', 'Budget 2024', 'é', '😀', "it's", 'a.b', 'a(1)', 'Data-1']);
    expect(out.names).toEqual(['Sheet1', 'Budget 2024', 'é', '😀', "it's", 'a.b', 'a(1)', 'Data-1']);
    expect(out.renamed).toEqual([]);
  });
  it('is no names for no sheets', () => {
    expect(fileSheetNames([])).toEqual({ names: [], renamed: [] });
  });
  it('has a limit of 31', () => {
    expect(SHEET_NAME_MAX).toBe(31);
  });
  it('replaces each of the seven forbidden characters with an underscore and reports the change', () => {
    const out = fileSheetNames(['a[b]c:d*e?f/g\\h']);
    expect(out.names).toEqual(['a_b_c_d_e_f_g_h']);
    expect(out.renamed).toEqual([{ from: 'a[b]c:d*e?f/g\\h', to: 'a_b_c_d_e_f_g_h' }]);
    for (const c of '[]:*?/\\') expect(names(`x${c}y`)).toEqual(['x_y']);
  });
  it('cuts a name to 31 code units and keeps one of exactly 31', () => {
    expect(names('a'.repeat(31))).toEqual(['a'.repeat(31)]);
    expect(names('a'.repeat(32))).toEqual(['a'.repeat(31)]);
    expect(names('a'.repeat(32_767))).toEqual(['a'.repeat(31)]);
    expect(fileSheetNames(['a'.repeat(32)]).renamed).toEqual([{ from: 'a'.repeat(32), to: 'a'.repeat(31) }]);
  });
  it('never cuts a surrogate pair in half', () => {
    // 30 letters and an emoji: the pair would end at 32, so it goes whole
    expect(names(`${'a'.repeat(30)}😀`)).toEqual(['a'.repeat(30)]);
    expect(names(`${'a'.repeat(29)}😀`)).toEqual([`${'a'.repeat(29)}😀`]);
    expect(names('😀'.repeat(40))).toEqual(['😀'.repeat(15)]);
  });
  it('takes the apostrophes off both ends, also after a cut or a replacement', () => {
    expect(names("'abc'")).toEqual(['abc']);
    expect(names("'''abc'''")).toEqual(['abc']);
    expect(names("a'b")).toEqual(["a'b"]);
    expect(names(`${'a'.repeat(30)}'b`)).toEqual(['a'.repeat(30)]);
    expect(names("'[a]'")).toEqual(["_a_"]);
    expect(names("[']")).toEqual(["_'_"]);
  });
  it('gives "Sheet" for nothing: empty, only white space, only apostrophes, not text at all', () => {
    expect(names('')).toEqual(['Sheet']);
    expect(names(' ')).toEqual(['Sheet']);
    expect(names(' \t\n ')).toEqual(['Sheet']);
    expect(names("'")).toEqual(['Sheet']);
    expect(names("'''")).toEqual(['Sheet']);
    expect(names(undefined, null, 5, {}, [], true, Symbol('s'))).toEqual(['Sheet', 'Sheet (2)', 'Sheet (3)', 'Sheet (4)', 'Sheet (5)', 'Sheet (6)', 'Sheet (7)']);
    expect(fileSheetNames([5]).renamed).toEqual([{ from: '', to: 'Sheet' }]);
  });
  it('keeps white space inside or at the end of a name that has other characters', () => {
    expect(names(' a ')).toEqual([' a ']);
    expect(names('a b')).toEqual(['a b']);
  });
  it('replaces a control character or a lone surrogate (XML cannot hold them in an attribute), and keeps tab and line feed, which a reference can', () => {
    expect(names('a\u0001b')).toEqual(['a_b']);
    expect(names('a\u0000b\u001Fc\uFFFEd\uFFFFe')).toEqual(['a_b_c_d_e']);
    expect(names('a\uD800b')).toEqual(['a_b']);
    expect(names('a\uDC00b')).toEqual(['a_b']);
    expect(names('\u0001')).toEqual(['_']);
    expect(names('a\tb')).toEqual(['a\tb']);
  });
  it('renames "History" without regard to case, and keeps a name that only starts with it', () => {
    expect(names('History')).toEqual(['History_']);
    expect(names('history')).toEqual(['history_']);
    expect(names('HISTORY')).toEqual(['HISTORY_']);
    expect(names("'History'")).toEqual(['History_']);
    expect(names('Histories', 'History 2', ' History', 'Historyy')).toEqual(['Histories', 'History 2', ' History', 'Historyy']);
  });
  it('gives the second of two names that meet without regard to case a number, and keeps the first', () => {
    const out = fileSheetNames(['Data', 'data', 'DATA', 'Data']);
    expect(out.names).toEqual(['Data', 'data (2)', 'DATA (3)', 'Data (4)']);
    expect(out.renamed).toEqual([
      { from: 'data', to: 'data (2)' },
      { from: 'DATA', to: 'DATA (3)' },
      { from: 'Data', to: 'Data (4)' },
    ]);
  });
  it('compares by upper-casing, so what upper-cases alike is alike (unicode, final sigma, the sharp s)', () => {
    expect(names('straße', 'STRASSE')).toEqual(['straße', 'STRASSE (2)']);
    expect(names('ǆ', 'ǅ', 'Ǆ')).toEqual(['ǆ', 'ǅ (2)', 'Ǆ (3)']);
    expect(names('σ', 'ς', 'Σ')).toEqual(['σ', 'ς (2)', 'Σ (3)']);
    expect(names('é', 'É')).toEqual(['é', 'É (2)']);
    expect(names('ı', 'I')).toEqual(['ı', 'I (2)']); // (dotless i upper-cases to I)
  });
  it('does not take a number that a later name has already: it goes on to the next free one', () => {
    expect(names('a', 'a (2)', 'A')).toEqual(['a', 'a (2)', 'A (3)']);
    expect(names('a', 'a', 'a (2)')).toEqual(['a', 'a (2)', 'a (2) (2)']);
    expect(names('a', 'a', 'a', 'a (3)')).toEqual(['a', 'a (2)', 'a (3)', 'a (3) (2)']);
  });
  it('keeps a suffixed name within 31 by cutting the base', () => {
    const base = 'b'.repeat(31);
    const out = names(base, base, base);
    expect(out).toEqual([base, `${'b'.repeat(27)} (2)`, `${'b'.repeat(27)} (3)`]);
    for (const name of out) expect(name.length).toBeLessThanOrEqual(31);
    const many = names(...Array.from({ length: 120 }, () => base));
    expect(new Set(many.map((n) => n.toUpperCase())).size).toBe(120);
    expect(many.every((n) => n.length <= 31)).toBe(true);
    expect(many[99]).toBe(`${'b'.repeat(25)} (100)`);
  });
  it('cuts the base of a suffixed name without splitting a surrogate pair', () => {
    // 'ab', 13 pairs and 'abc' is 31 long: the suffix " (2)" leaves 27, which would end in the middle of the 13th pair
    const base = `ab${'😀'.repeat(13)}abc`;
    expect(base).toHaveLength(31);
    const [first, second] = names(base, base);
    expect(first).toBe(base);
    expect(second).toBe(`ab${'😀'.repeat(12)} (2)`);
    expect(second).toHaveLength(30);
    expect(second).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])/);
    const [, third] = names('😀'.repeat(15) + 'a', '😀'.repeat(15) + 'a');
    expect(third).toBe(`${'😀'.repeat(13)} (2)`);
  });
  it('compares names after they are made fit (a cut or a replacement can make two alike)', () => {
    expect(names('a'.repeat(40), 'a'.repeat(31))).toEqual(['a'.repeat(31), `${'a'.repeat(27)} (2)`]);
    expect(names('a:b', 'a/b', 'A?B')).toEqual(['a_b', 'a_b (2)', 'A_B (3)']);
    expect(names('History', 'history_')).toEqual(['History_', 'history_ (2)']);
    expect(names("'x'", 'x')).toEqual(['x', 'x (2)']);
  });
  it('reports only the names that changed, with the name the model had and the one in the file', () => {
    const out = fileSheetNames(['ok', 'a:b', 'ok2', 'OK']);
    expect(out.renamed).toEqual([
      { from: 'a:b', to: 'a_b' },
      { from: 'OK', to: 'OK (2)' },
    ]);
  });
  it('treats names that are hostile keys of an object as names', () => {
    expect(names('__proto__', 'constructor', 'toString', 'hasOwnProperty', '__PROTO__')).toEqual(['__proto__', 'constructor', 'toString', 'hasOwnProperty', '__PROTO__ (2)']);
  });
  it('gives every output name a legal form, for a spread of hostile input', () => {
    const hostile = ['', ' ', "'", '[', ']', ':', '*', '?', '/', '\\', 'History', 'x'.repeat(100), '😀'.repeat(50), "'a'", '\u0001', '\uD800', ...Array.from({ length: 50 }, (_, i) => `n${i % 7}`)];
    const out = names(...hostile);
    expect(out).toHaveLength(hostile.length);
    expect(new Set(out.map((n) => n.toUpperCase())).size).toBe(out.length);
    for (const name of out) {
      expect(name.length).toBeGreaterThanOrEqual(1);
      expect(name.length).toBeLessThanOrEqual(31);
      expect(name).not.toMatch(/[[\]:*?/\\]/);
      expect(name.startsWith("'") || name.endsWith("'")).toBe(false);
      expect(name.toUpperCase()).not.toBe('HISTORY');
      expect(name.trim()).not.toBe('');
    }
  });
});

describe('the rules the editor, the reader and the writer share', () => {
  it('folds a name by upper-casing it, as Excel does', () => {
    expect(foldSheetName('Data')).toBe('DATA');
    expect(foldSheetName('ß')).toBe('SS');
    expect(foldSheetName('a ')).not.toBe(foldSheetName('a'));
  });
  it('puts a suffix after a name within 31 code units, cutting the end of the name and never half a pair', () => {
    expect(withSuffix('abc', ' (2)')).toBe('abc (2)');
    expect(withSuffix('a'.repeat(31), ' (2)')).toBe(`${'a'.repeat(27)} (2)`);
    expect(withSuffix('a'.repeat(27), ' (2)')).toBe(`${'a'.repeat(27)} (2)`);
    expect(withSuffix(`${'a'.repeat(26)}😀b`, ' (2)')).toBe(`${'a'.repeat(26)} (2)`);
    expect(withSuffix('abc', '')).toBe('abc');
    expect(withSuffix('a'.repeat(40), '')).toBe('a'.repeat(31));
  });
  it('keeps apart the names that a lower-casing reader would join, and the ones Excel would (İ, ß, σ)', () => {
    const { names } = fileSheetNames(['İ', 'i̇', 'ß', 'SS', 'σ', 'ς']);
    expect(new Set(names.map((n) => n.toUpperCase())).size).toBe(names.length);
    expect(new Set(names.map((n) => n.toLowerCase())).size).toBe(names.length);
    expect(names[0]).toBe('İ');
    expect(names[1]).toBe('i̇ (2)');
  });
  it('is the one rule: the names a caller gives and the names it gets back are the same list in order', () => {
    const given = ['Q1', 'q1', 'a:b', 'a_b', '', 'History', 'x'.repeat(40)];
    const { names, renamed } = fileSheetNames(given);
    expect(names).toHaveLength(given.length);
    expect(renamed.map((r) => r.to)).toEqual(names.filter((n, i) => n !== given[i]));
  });
});

