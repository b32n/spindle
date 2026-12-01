import { ARG_CLASS_FAMILIES, UNSETTLED, argClass, hasArgClasses } from './arg-classes';
import { getAllFunctionDocs } from './catalog';
import { withImplicitIntersection } from '../../export/xlsx-formulas';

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

// THE ORACLE: one row per function and argument, written from the function's documentation and not from the table in arg-classes.ts, and checked through what the import does with
// a range in that argument (not through `argClass`): in a legacy formula a range there is
//   'value'   intersected (`LEN(A1:A3)` is `LEN(@A1:A3)`), as is an expression over it
//   'whole'   a bare range stays as it is (`SUM(A1:A3)`), an expression over it is intersected (`SUM(A1:A3*2)` is `SUM(@A1:A3*2)`)
//   'array'   nothing is intersected, an expression over it included (`SUMPRODUCT(A1:A3*2)`)
//   'result'  the argument is the result of the call and is intersected where the call's own place is (`IF(c,A1:A3,0)`), and not where the call sits as a whole argument of a function taking references
// The sources are named per family below (Microsoft's function reference, or LibreOffice's parameter classes of its OOXML import); where a row rests on the author's own reading, the comment says so.
// None of it was checked against Excel itself in this environment.
const ORACLE: Array<[string, Array<[string, string[], string[]?]>]> = [
  // MATH (Microsoft's function reference: SUM, AVERAGE, COUNT, MAX, MIN, PRODUCT, ... document `number1, [number2]` as numbers, arrays or references; SUMPRODUCT documents
  // `array1, [array2]`; SUMIF(S)/COUNTIF(S)/AVERAGEIF(S) a `range` plus a `criteria` value; the scalar functions (ABS, ROUND, MOD, trig...) take a `number`. LibreOffice cross-check: its
  // OOXML import gives the aggregates a reference class, SUMPRODUCT array classes and the scalar functions value classes. Read from memory of those pages and of
  // formulabase.cxx, not re-checked against Excel here. SUMIFS' criteria pairs and MAXIFS/MINIFS: the author's own reading, see `UNSETTLED` for the latter)
  ['math', [
    ['SUM', ['whole'], ['whole']], ['AVERAGE', ['whole'], ['whole']], ['COUNT', ['whole'], ['whole']], ['COUNTA', ['whole'], ['whole']], ['MAX', ['whole'], ['whole']],
    ['MIN', ['whole'], ['whole']], ['PRODUCT', ['whole'], ['whole']], ['SUMSQ', ['whole'], ['whole']], ['GCD', ['whole'], ['whole']], ['LCM', ['whole'], ['whole']],
    ['COUNTBLANK', ['whole']], ['SUMPRODUCT', ['array'], ['array']], ['SUMX2MY2', ['array', 'array']], ['SUMX2PY2', ['array', 'array']], ['SUMXMY2', ['array', 'array']],
    ['SUMIF', ['whole', 'value', 'whole']], ['SUMIFS', ['whole', 'whole', 'value'], ['whole', 'value']], ['COUNTIF', ['whole', 'value']],
    ['COUNTIFS', ['whole', 'value'], ['whole', 'value']], ['AVERAGEIF', ['whole', 'value', 'whole']], ['AVERAGEIFS', ['whole', 'whole', 'value'], ['whole', 'value']],
    ['SUBTOTAL', ['value', 'whole'], ['whole']], ['AGGREGATE', ['value', 'value', 'array'], ['array']], ['MAXIFS', ['array', 'array', 'array'], ['array', 'array']],
    ['MINIFS', ['array', 'array', 'array'], ['array', 'array']], ['ABS', ['value']], ['SIGN', ['value']], ['INT', ['value']], ['TRUNC', ['value', 'value']],
    ['ROUND', ['value', 'value']], ['ROUNDUP', ['value', 'value']], ['ROUNDDOWN', ['value', 'value']], ['MROUND', ['value', 'value']], ['CEILING', ['value', 'value']],
    ['FLOOR', ['value', 'value']], ['MOD', ['value', 'value']], ['POWER', ['value', 'value']], ['SQRT', ['value']], ['EXP', ['value']], ['LN', ['value']],
    ['LOG', ['value', 'value']], ['LOG10', ['value']], ['RAND', []], ['RANDBETWEEN', ['value', 'value']], ['SIN', ['value']], ['COS', ['value']], ['TAN', ['value']],
    ['ASIN', ['value']], ['ACOS', ['value']], ['ATAN', ['value']], ['ATAN2', ['value', 'value']], ['SINH', ['value']], ['COSH', ['value']], ['TANH', ['value']],
    ['ASINH', ['value']], ['ACOSH', ['value']], ['ATANH', ['value']], ['PI', []], ['RADIANS', ['value']], ['DEGREES', ['value']], ['FACT', ['value']],
    ['FACTDOUBLE', ['value']], ['COMBIN', ['value', 'value']], ['PERMUT', ['value', 'value']], ['EVEN', ['value']], ['ODD', ['value']], ['ISEVEN', ['value']],
    ['ISODD', ['value']], ['CEILING.MATH', ['value', 'value', 'value']], ['FLOOR.MATH', ['value', 'value', 'value']], ['SQRTPI', ['value']],
    ['QUOTIENT', ['value', 'value']],
  ]],
  // LOGICAL (Microsoft's pages: AND/OR/XOR take `logical1, ...` logical values or ranges that hold them (references); NOT a `logical` value; IF's branches are
  // `value_if_true/false`, and IF is the classic function that returns a reference (`SUM(IF(c,A1:A3,B1:B3))` needs no Ctrl+Shift+Enter): pass-through. IFERROR and IFNA: both
  // arguments are `value` on their pages and the call returns a value: both are intersected (the reviewer of the first round asked for the first; the second is the author's own
  // reading of `value_if_error`, which is a value on the page). IFS and SWITCH: unsettled, arrays)
  ['logical', [
    ['AND', ['whole'], ['whole']], ['OR', ['whole'], ['whole']], ['XOR', ['whole'], ['whole']], ['NOT', ['value']], ['TRUE', []], ['FALSE', []],
    ['IF', ['value', 'result', 'result']], ['IFERROR', ['value', 'value']], ['IFNA', ['value', 'value']], ['IFS', ['array', 'array'], ['array', 'array']],
    ['SWITCH', ['array', 'array', 'array'], ['array', 'array']],
  ]],
  // TEXT (Microsoft's pages: every argument of LEN, LEFT, MID, SUBSTITUTE, UPPER, TEXT, VALUE, ... is `text` or a `number`, a value. CONCATENATE: `text1, ...` values;
  // CONCAT and TEXTJOIN document ranges: unsettled, arrays; T: unsettled)
  ['text', [
    ['CONCAT', ['array'], ['array']], ['CONCATENATE', ['value'], ['value']], ['TEXTJOIN', ['array', 'array', 'array'], ['array']], ['LEFT', ['value', 'value']],
    ['RIGHT', ['value', 'value']], ['MID', ['value', 'value', 'value']], ['LEN', ['value']], ['FIND', ['value', 'value', 'value']],
    ['SEARCH', ['value', 'value', 'value']], ['SUBSTITUTE', ['value', 'value', 'value', 'value']], ['REPLACE', ['value', 'value', 'value', 'value']],
    ['UPPER', ['value']], ['LOWER', ['value']], ['PROPER', ['value']], ['TRIM', ['value']], ['TEXT', ['value', 'value']], ['VALUE', ['value']],
    ['REPT', ['value', 'value']], ['CHAR', ['value']], ['CODE', ['value']], ['EXACT', ['value', 'value']], ['CLEAN', ['value']],
    ['NUMBERVALUE', ['value', 'value', 'value']], ['UNICHAR', ['value']], ['UNICODE', ['value']], ['FIXED', ['value', 'value', 'value']], ['DOLLAR', ['value', 'value']],
    ['BASE', ['value', 'value', 'value']], ['DECIMAL', ['value', 'value']], ['ROMAN', ['value', 'value']], ['ARABIC', ['value']], ['T', ['array']],
  ]],
  // LOOKUP (Microsoft's pages: VLOOKUP/HLOOKUP `lookup_value` is a value, `table_array` an array or reference taken whole, `col_index_num`/`range_lookup` values; MATCH
  // `lookup_value` a value, `lookup_array` taken whole; LOOKUP's vectors are arrays (`LOOKUP(2,1/(..),..)` needs no Ctrl+Shift+Enter); INDEX's `array` is an array (`INDEX(..,0)`
  // idiom) and its indexes values; CHOOSE's index is a value and its values pass through (returns a reference); ROWS/COLUMNS take an `array` or reference whole; ADDRESS and
  // HYPERLINK values. XLOOKUP/XMATCH: unsettled)
  ['lookup', [
    ['VLOOKUP', ['value', 'whole', 'value', 'value']], ['HLOOKUP', ['value', 'whole', 'value', 'value']], ['MATCH', ['value', 'whole', 'value']],
    ['LOOKUP', ['value', 'array', 'array']], ['INDEX', ['array', 'value', 'value']], ['CHOOSE', ['value', 'result'], ['result']], ['ROWS', ['whole']],
    ['COLUMNS', ['whole']], ['ADDRESS', ['value', 'value', 'value', 'value', 'value']], ['HYPERLINK', ['value', 'value']],
    ['XLOOKUP', ['array', 'array', 'array', 'array', 'array', 'array']], ['XMATCH', ['array', 'array', 'array', 'array']],
  ]],
  // STATS (Microsoft's pages: MEDIAN, MODE, VAR, STDEV, GEOMEAN take `number1, ...` (references); PERCENTILE, QUARTILE, LARGE, SMALL an `array` and a value `k`; RANK a value
  // and a `ref` and a value; the paired functions (CORREL, SLOPE, FORECAST, FREQUENCY ...) arrays. The classification of the first group as reference parameters (`LARGE(IF(..))`
  // needs Ctrl+Shift+Enter) is the long-known CSE behaviour; LibreOffice's class for them is a reference or value-array parameter, read from memory)
  ['stats', [
    ['MEDIAN', ['whole'], ['whole']], ['MODE', ['whole'], ['whole']], ['MODE.SNGL', ['whole'], ['whole']], ['VAR', ['whole'], ['whole']], ['VARP', ['whole'], ['whole']],
    ['VAR.S', ['whole'], ['whole']], ['VAR.P', ['whole'], ['whole']], ['STDEV', ['whole'], ['whole']], ['STDEVP', ['whole'], ['whole']],
    ['STDEV.S', ['whole'], ['whole']], ['STDEV.P', ['whole'], ['whole']], ['GEOMEAN', ['whole'], ['whole']], ['PERCENTILE', ['whole', 'value']],
    ['PERCENTILE.INC', ['whole', 'value']], ['PERCENTILE.EXC', ['whole', 'value']], ['QUARTILE', ['whole', 'value']], ['QUARTILE.INC', ['whole', 'value']],
    ['QUARTILE.EXC', ['whole', 'value']], ['LARGE', ['whole', 'value']], ['SMALL', ['whole', 'value']], ['RANK', ['value', 'whole', 'value']],
    ['RANK.EQ', ['value', 'whole', 'value']], ['CORREL', ['array', 'array']], ['COVAR', ['array', 'array']], ['SLOPE', ['array', 'array']],
    ['INTERCEPT', ['array', 'array']], ['RSQ', ['array', 'array']], ['FORECAST', ['value', 'array', 'array']], ['FORECAST.LINEAR', ['value', 'array', 'array']],
    ['FREQUENCY', ['array', 'array']],
  ]],
  // DATE (Microsoft's pages: every argument is a `serial_number`, a date or a number, a value; the `holidays` of NETWORKDAYS/WORKDAY(.INTL) are `an optional range of dates`: a
  // reference. The holiday classes are the author's own reading)
  ['date', [
    ['TODAY', []], ['NOW', []], ['DATE', ['value', 'value', 'value']], ['TIME', ['value', 'value', 'value']], ['YEAR', ['value']], ['MONTH', ['value']],
    ['DAY', ['value']], ['HOUR', ['value']], ['MINUTE', ['value']], ['SECOND', ['value']], ['WEEKDAY', ['value', 'value']], ['WEEKNUM', ['value', 'value']],
    ['EDATE', ['value', 'value']], ['EOMONTH', ['value', 'value']], ['DATEDIF', ['value', 'value', 'value']], ['NETWORKDAYS', ['value', 'value', 'whole']],
    ['WORKDAY', ['value', 'value', 'whole']], ['DATEVALUE', ['value']], ['TIMEVALUE', ['value']], ['DAYS', ['value', 'value']], ['DAYS360', ['value', 'value', 'value']],
    ['YEARFRAC', ['value', 'value', 'value']], ['ISOWEEKNUM', ['value']], ['WORKDAY.INTL', ['value', 'value', 'value', 'whole']],
    ['NETWORKDAYS.INTL', ['value', 'value', 'value', 'whole']],
  ]],
  // INFORMATION (Microsoft's pages for the IS functions: `value` is the value to test, so `ISBLANK(A1:A3)` is ISBLANK of one cell in a legacy formula; TYPE, ERROR.TYPE the same;
  // N: unsettled)
  ['information', [
    ['ISBLANK', ['value']], ['ISNUMBER', ['value']], ['ISTEXT', ['value']], ['ISLOGICAL', ['value']], ['ISERROR', ['value']], ['ISERR', ['value']], ['ISNA', ['value']],
    ['TYPE', ['value']], ['ERROR.TYPE', ['value']], ['NA', []], ['N', ['array']], ['ISNONTEXT', ['value']],
  ]],
  // FINANCIAL (Microsoft's pages: PMT, FV, PV, NPER, RATE ... take numbers (values); the cash-flow lists `values` of NPV/IRR/MIRR/XNPV/XIRR and FVSCHEDULE's `schedule` are
  // arrays or references taken whole. The author's own reading for XNPV/XIRR dates and FVSCHEDULE)
  ['financial', [
    ['PMT', ['value', 'value', 'value', 'value', 'value']], ['FV', ['value', 'value', 'value', 'value', 'value']], ['PV', ['value', 'value', 'value', 'value', 'value']],
    ['NPER', ['value', 'value', 'value', 'value', 'value']], ['RATE', ['value', 'value', 'value', 'value', 'value', 'value']], ['NPV', ['value', 'whole'], ['whole']],
    ['IRR', ['whole', 'value']], ['IPMT', ['value', 'value', 'value', 'value', 'value', 'value']], ['PPMT', ['value', 'value', 'value', 'value', 'value', 'value']],
    ['XNPV', ['value', 'whole', 'whole']], ['XIRR', ['whole', 'whole', 'value']], ['MIRR', ['whole', 'value', 'value']], ['SLN', ['value', 'value', 'value']],
    ['SYD', ['value', 'value', 'value', 'value']], ['DDB', ['value', 'value', 'value', 'value', 'value']], ['EFFECT', ['value', 'value']],
    ['NOMINAL', ['value', 'value']], ['RRI', ['value', 'value', 'value']], ['PDURATION', ['value', 'value', 'value']], ['ISPMT', ['value', 'value', 'value', 'value']],
    ['FVSCHEDULE', ['value', 'whole']],
  ]],
  // REFERENCE (Microsoft's pages: ROW/COLUMN take a `reference`; ISREF/ISFORMULA a `reference`; CELL's second argument a `reference`; OFFSET's `reference` is a reference and
  // rows, cols, height, width values; INDIRECT's `ref_text` and `a1` values)
  ['reference', [
    ['ROW', ['whole']], ['COLUMN', ['whole']], ['OFFSET', ['whole', 'value', 'value', 'value', 'value']], ['INDIRECT', ['value', 'value']], ['ISREF', ['whole']],
    ['ISFORMULA', ['whole']], ['CELL', ['value', 'whole']],
  ]],
  // ARRAY (dynamic-array era functions: Microsoft's pages do not say how a legacy formula reads a range there; SPLIT is not an Excel function: all unsettled, nothing is
  // intersected, which is the safe side)
  ['array', [
    ['SEQUENCE', ['array', 'array', 'array', 'array']], ['UNIQUE', ['array', 'array', 'array']], ['SORT', ['array', 'array', 'array', 'array']],
    ['SORTBY', ['array', 'array', 'array'], ['array', 'array']], ['FILTER', ['array', 'array', 'array']], ['SPLIT', ['array', 'array', 'array', 'array']],
    ['TRANSPOSE', ['array']],
  ]],
];

type Word = 'value' | 'whole' | 'array' | 'result';
const oracleRows: Array<[string, number, Word]> = [];
for (const [, family] of ORACLE) {
  for (const [name, fixed, repeat] of family) {
    fixed.forEach((w, i) => oracleRows.push([name, i, w as Word]));
    // the group that repeats: its first two turns
    if (repeat) for (let turn = 0; turn < 2; turn++) repeat.forEach((w, i) => oracleRows.push([name, fixed.length + turn * repeat.length + i, w as Word]));
  }
}

/** The import's rewrite of a call with a range in argument `index`, in three places: alone, as `range*2`, and as the argument of SUM. */
function probe(name: string, index: number): { bare: boolean; arithmetic: boolean; insideSum: boolean } {
  const call = (operand: string): string => `${name}(${Array.from({ length: index }, () => '1').join(',')}${index > 0 ? ',' : ''}${operand})`;
  const at = (formula: string, operand: string) => withImplicitIntersection(formula) === formula.replace(operand, `@${operand}`);
  const bare = call('A1:A3');
  const arithmetic = call('A1:A3*2');
  const inside = `SUM(${call('A1:A3')})`;
  return {
    bare: at(bare, 'A1:A3'),
    arithmetic: at(arithmetic, 'A1:A3'),
    insideSum: at(inside, 'A1:A3'),
  };
}

const EXPECTED: Record<Word, { bare: boolean; arithmetic: boolean; insideSum: boolean }> = {
  value: { bare: true, arithmetic: true, insideSum: true },
  whole: { bare: false, arithmetic: true, insideSum: false },
  array: { bare: false, arithmetic: false, insideSum: false },
  result: { bare: true, arithmetic: true, insideSum: false },
};

describe('the oracle of argument classes', () => {
  it('has a row for every function of the catalog and for no other, with as many arguments as the catalog lists', () => {
    const catalog = getAllFunctionDocs();
    expect(ORACLE.flatMap(([, family]) => family.map(([name]) => name)).sort()).toEqual(catalog.map((d) => d.name).sort());
    for (const [family, rows] of ORACLE) {
      for (const [name, fixed, repeat] of rows) {
        const doc = catalog.find((d) => d.name === name) as (typeof catalog)[number];
        expect(doc.category).toBe(family);
        expect(doc.args.length === fixed.length || (repeat !== undefined && doc.args.length === fixed.length + 1)).toBe(true);
      }
    }
  });

  it.each(oracleRows)('%s argument %i: %s', (name, index, word) => {
    expect(probe(name, index)).toEqual(EXPECTED[word]);
  });
});
