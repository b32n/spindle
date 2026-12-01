import {
  BUILTIN_NAME_PREFIX,
  DEFINED_NAME_MAX_LENGTH,
  definedNameProblem,
  describeDefinedNameProblem,
  foldDefinedName,
  hasBuiltinPrefix,
  isKeptBuiltinName,
  isStorableDefinedName,
  looksLikeCellReference,
  usableDefinedNames,
  canonicalDefinedName,
  type DefinedNameProblem,
} from './defined-name';

describe('looksLikeCellReference: A1 and R1C1 forms', () => {
  it.each([
    ['A1', true], ['a1', true], ['XFD1048576', true], ['xfd1', true], ['AB12', true], ['Z99', true], ['ZZZ1', false], ['XFE1', false],
    ['XFD1048577', false], ['A0', false], ['AAAA1', false], ['A', false], ['1', false], ['A1B', false], ['TAX2023', true], ['TAXX2023', false],
    ['R', true], ['r', true], ['C', true], ['c', true], ['RC', true], ['rc', true], ['R1', true], ['R12', true], ['C1', true], ['C16384', true],
    ['C16385', true], ['C1048577', false], ['R1048576', true], ['R1048577', false], ['R0', false], ['C0', false], ['R1C1', true], ['r1c1', true], ['RC1', true], ['R1C', true],
    ['R1C16385', false], ['R0C1', false], ['RR', false], ['CR', false], ['R1C1C', false], ['Rate', false], ['Count', false], ['R_C', false], ['C1R1', false],
    ['', false], ['A1.', false], ['_A1', false],
  ])('%s -> %s', (text, expected) => {
    expect(looksLikeCellReference(text)).toBe(expected);
  });
});

describe('definedNameProblem', () => {
  const ok = ['Total', 'total_2024', '_hidden', '\\path', 'Tax.Rate', 'Δ', 'Straße', '日本', 'a', 'Q1_Sales', 'My.Name', 'ABCD1', 'x'.repeat(DEFINED_NAME_MAX_LENGTH)];
  it.each(ok)('accepts %s', (name) => {
    expect(definedNameProblem(name)).toBeUndefined();
  });

  const bad: Array<[unknown, DefinedNameProblem]> = [
    ['', 'empty'], [undefined, 'empty'], [null, 'empty'], [5, 'empty'], [{}, 'empty'], [[], 'empty'], [['a'], 'empty'],
    ['x'.repeat(DEFINED_NAME_MAX_LENGTH + 1), 'tooLong'],
    ['1abc', 'invalidCharacters'], ['a b', 'invalidCharacters'], ['a-b', 'invalidCharacters'], ['a!b', 'invalidCharacters'], ['a:b', 'invalidCharacters'],
    ['a\n', 'invalidCharacters'], [' a', 'invalidCharacters'], ['a ', 'invalidCharacters'], ['.a', 'invalidCharacters'], ['a$', 'invalidCharacters'], ['é́x', 'invalidCharacters'],
    ['a\u0000', 'invalidCharacters'], ['a/b', 'invalidCharacters'], ['a(1)', 'invalidCharacters'], ['a[1]', 'invalidCharacters'],
    ['A1', 'cellReference'], ['R1C1', 'cellReference'], ['r', 'cellReference'], ['C', 'cellReference'], ['XFD1', 'cellReference'],
    ['_xlnm.Print_Area', 'reserved'], ['_XLNM.foo', 'reserved'], ['True', 'reserved'], ['FALSE', 'reserved'], ['true', 'reserved'],
  ];
  it.each(bad)('refuses %j: %s', (name, problem) => {
    expect(definedNameProblem(name)).toBe(problem);
  });

  it('does not backtrack on a long run that nearly matches, and never throws on odd input', () => {
    const started = Date.now();
    for (const name of ['A'.repeat(255) + '!', '1'.repeat(255), `${'A1'.repeat(100)}-`, 'R'.repeat(255) + '1x', '\u{1F600}'.repeat(100)]) {
      expect(definedNameProblem(name)).toBeDefined();
    }
    expect(Date.now() - started).toBeLessThan(1000);
    for (const name of ['__proto__', 'constructor', 'toString', 'hasOwnProperty']) expect(definedNameProblem(name)).toBeUndefined();
  });

  it('describes every problem with a sentence', () => {
    for (const problem of ['empty', 'tooLong', 'invalidCharacters', 'cellReference', 'reserved'] as const) {
      expect(describeDefinedNameProblem(problem)).toMatch(/\.$/);
    }
    expect(new Set(['empty', 'tooLong', 'invalidCharacters', 'cellReference', 'reserved'].map((p) => describeDefinedNameProblem(p as DefinedNameProblem))).size).toBe(5);
  });
});

describe('built-in names and folding', () => {
  it('folds with the invariant upper-casing sheet names use', () => {
    expect(foldDefinedName('ß')).toBe('SS');
    expect(foldDefinedName('Total')).toBe('TOTAL');
    expect(foldDefinedName('σ')).toBe(foldDefinedName('ς'));
    expect(foldDefinedName('i')).toBe('I');
    expect(foldDefinedName('İ')).not.toBe(foldDefinedName('i'));
  });

  it('knows the prefix and the two built-ins the editor keeps, in any case', () => {
    expect(BUILTIN_NAME_PREFIX).toBe('_xlnm.');
    expect(hasBuiltinPrefix('_xlnm.Print_Area')).toBe(true);
    expect(hasBuiltinPrefix('_XLNM._FilterDatabase')).toBe(true);
    expect(hasBuiltinPrefix('xlnm.Print_Area')).toBe(false);
    expect(hasBuiltinPrefix('')).toBe(false);
    expect(isKeptBuiltinName('_xlnm.Print_Area')).toBe(true);
    expect(isKeptBuiltinName('_XLNM.PRINT_TITLES')).toBe(true);
    expect(isKeptBuiltinName('_xlnm._FilterDatabase')).toBe(false);
    expect(isKeptBuiltinName('Print_Area')).toBe(false);
  });

  it('isStorableDefinedName: a valid name or one of the two built-ins, nothing else', () => {
    expect(isStorableDefinedName('Total')).toBe(true);
    expect(isStorableDefinedName('_xlnm.Print_Titles')).toBe(true);
    expect(isStorableDefinedName('_xlnm._FilterDatabase')).toBe(false);
    expect(isStorableDefinedName('A1')).toBe(false);
    expect(isStorableDefinedName(7)).toBe(false);
    expect(isStorableDefinedName(undefined)).toBe(false);
  });
});

describe('usableDefinedNames', () => {
  const names = (...defs: Array<[string, boolean | 'relative' | string[]]>) => [...usableDefinedNames(defs.map(([name, support]) => ({ name, support })))].sort();

  it('a name that uses no name is usable when supported; a text-only one is not', () => {
    expect(names(['A', true], ['B', false])).toEqual(['A']);
  });

  it('a name kept as text because of a relative reference is not usable, and nor is a name that uses it', () => {
    expect(names(['A', 'relative'], ['B', ['A']], ['C', true])).toEqual(['C']);
  });

  it('a name is usable when every name it uses is, through any depth', () => {
    expect(names(['A', true], ['B', ['A']], ['C', ['B', 'A']], ['D', ['C']])).toEqual(['A', 'B', 'C', 'D']);
    expect(names(['A', false], ['B', ['A']], ['C', ['B']])).toEqual([]);
  });

  it('a name that uses a name that is not defined, a cycle, and itself are not usable', () => {
    expect(names(['A', ['MISSING']], ['B', ['C']], ['C', ['B']], ['S', ['S']], ['OK', true], ['U', ['OK']])).toEqual(['OK', 'U']);
  });

  it('names are compared as the names fold, whatever the scope: every definition of a name must be supported', () => {
    expect(names(['x', true], ['X', false], ['y', true], ['Y', true], ['z', ['Y']])).toEqual(['Y', 'Z']);
  });

  it('is linear: a chain of 100,000 names that use the one before is answered at once', () => {
    const defs = [{ name: 'N0', support: true as boolean | string[] }];
    for (let i = 1; i < 100_000; i++) defs.push({ name: `N${i}`, support: [`N${i - 1}`] });
    const started = Date.now();
    expect(usableDefinedNames(defs).size).toBe(100_000);
    expect(Date.now() - started).toBeLessThan(5000);
  });

  it('does not fail on a name that is a property of Object.prototype', () => {
    expect(names(['__proto__', true], ['constructor', ['TOSTRING']], ['toString', true], ['hasOwnProperty', ['__PROTO__']])).toEqual(['CONSTRUCTOR', 'HASOWNPROPERTY', 'TOSTRING', '__PROTO__']);
  });
});

describe('canonicalDefinedName', () => {
  it('gives the print area and titles the case Excel writes, in any case, and leaves every other name alone', () => {
    for (const name of ['_xlnm.print_area', '_XLNM.PRINT_AREA', '_xlnm.Print_Area']) expect(canonicalDefinedName(name)).toBe('_xlnm.Print_Area');
    for (const name of ['_xlnm.print_titles', '_XLNM.PRINT_TITLES']) expect(canonicalDefinedName(name)).toBe('_xlnm.Print_Titles');
    for (const name of ['_xlnm._FilterDatabase', 'Total', '_xlnm.Print_Areas', '', '__proto__']) expect(canonicalDefinedName(name)).toBe(name);
  });
});
