import { ARG_CLASS_FAMILIES, UNSETTLED, argClass, hasArgClasses } from './arg-classes';
import { getAllFunctionDocs } from './catalog';

describe('argument classes of the catalog functions', () => {
  const entries = new Map<string, string>();
  for (const [, family] of ARG_CLASS_FAMILIES) for (const [name, spec] of Object.entries(family)) entries.set(name, spec);

  it('every catalog function has exactly one entry, and nothing else has one', () => {
    const catalog = getAllFunctionDocs().map((d) => d.name).sort();
    expect([...entries.keys()].sort()).toEqual(catalog);
    const total = ARG_CLASS_FAMILIES.reduce((n, [, family]) => n + Object.keys(family).length, 0);
    expect(total).toBe(catalog.length); // no function in two families
  });

  it('every spec uses the four classes, has at most one `+`, and describes as many arguments as the catalog lists', () => {
    for (const doc of getAllFunctionDocs()) {
      const spec = entries.get(doc.name) as string;
      expect(spec).toMatch(/^[srap]*(\+[srap]+)?$/);
      const [fixed, repeat = ''] = spec.split('+');
      const variadic = doc.args.some((a) => a.variadic);
      // a variadic function repeats a group; the others have exactly the arguments the catalog lists
      if (variadic) {
        // the catalog's last argument is the repeating one (a pair for SUMIFS: `criteria_range, criterion`)
        expect(repeat.length).toBeGreaterThan(0);
        expect(fixed.length).toBe(doc.args.length - 1);
      } else {
        expect(repeat).toBe('');
        expect(fixed.length).toBe(doc.args.length);
      }
    }
  });

  it('the functions marked unsettled are arrays or the documented exceptions, and exist in the catalog', () => {
    for (const name of UNSETTLED) {
      expect(entries.has(name)).toBe(true);
      expect(entries.get(name)).toMatch(/a/);
    }
  });

  // the oracle: documented behaviour of the classic functions (Microsoft's pages, CSE guidance)
  it.each([
    ['LEN', 0, 's'], ['ABS', 0, 's'], ['ROUND', 1, 's'], ['IF', 0, 's'], ['IF', 1, 'p'], ['IF', 2, 'p'], ['SUM', 0, 'r'], ['SUM', 7, 'r'], ['SUMPRODUCT', 3, 'a'],
    ['INDEX', 0, 'a'], ['INDEX', 1, 's'], ['MATCH', 0, 's'], ['MATCH', 1, 'r'], ['VLOOKUP', 0, 's'], ['VLOOKUP', 1, 'r'], ['LOOKUP', 1, 'a'], ['CHOOSE', 0, 's'],
    ['CHOOSE', 3, 'p'], ['SUMIFS', 0, 'r'], ['SUMIFS', 2, 's'], ['SUMIFS', 3, 'r'], ['SUMIFS', 4, 's'], ['SUMIFS', 5, 'r'], ['SUBTOTAL', 0, 's'], ['SUBTOTAL', 2, 'r'],
    ['concat', 0, 'a'], ['CONCATENATE', 4, 's'], ['COUNTIF', 1, 's'], ['LARGE', 0, 'r'], ['LARGE', 1, 's'], ['CORREL', 1, 'a'], ['NETWORKDAYS', 2, 'r'], ['ISNUMBER', 0, 's'],
  ])('%s argument %i is %s', (name, index, expected) => {
    expect(argClass(name as string, index as number)).toBe(expected);
  });

  it('a function the table does not know, and an argument past the spec, are arrays (nothing is intersected)', () => {
    expect(argClass('NOSUCH', 0)).toBe('a');
    expect(argClass('__proto__', 0)).toBe('a');
    expect(argClass('constructor', 0)).toBe('a');
    expect(argClass('LEN', 1)).toBe('a');
    expect(hasArgClasses('len')).toBe(true);
    expect(hasArgClasses('toString')).toBe(false);
  });
});
