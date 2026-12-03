import { ARG_CLASS_FAMILIES, UNVERIFIED, argClass, hasArgClasses, isUnverified } from './arg-classes';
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

  it('the unverified positions name functions of the catalog, and the entry there is an array', () => {
    for (const [name, ranges] of UNVERIFIED) {
      expect(entries.has(name)).toBe(true);
      for (const [from, to] of ranges) {
        expect(from).toBeLessThanOrEqual(to);
        for (let i = from; i <= Math.min(to, 8); i++) expect(argClass(name, i)).toBe('a');
      }
    }
    expect(isUnverified('xlookup', 0)).toBe(true);
    expect(isUnverified('XLOOKUP', 1)).toBe(false);
    expect(isUnverified('XLOOKUP', 9)).toBe(true);
    expect(isUnverified('LEN', 0)).toBe(false);
  });

  // spot rows (the whole table is the oracle below, with its sources)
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

// THE ORACLE: one row per function, with its source, and per argument (the first two turns of a repeating group) the word for what the import does with a range there, checked through
// the import (`withImplicitIntersection`) and not through `argClass`. In a legacy formula a range in that argument is
//   'value'       intersected (`LEN(A1:A3)` is `LEN(@A1:A3)`), as is an expression over it
//   'whole'       a bare range stays as it is (`SUM(A1:A3)`), an expression over it is intersected (`SUM(A1:A3*2)` is `SUM(@A1:A3*2)`)
//   'array'       nothing is intersected, an expression over it included (`SUMPRODUCT(A1:A3*2)`)
//   'result'      the argument is the result of the call and is intersected where the call's own place is (`IF(c,A1:A3,0)`), and not where the call sits as a whole argument of a function taking references
//   'unverified'  no source settles it: unchanged from before S8b, no `@` is added (the same behaviour as 'array'); the position is in `UNVERIFIED`
// SOURCE of every row: the second field, the function's row in LibreOffice's `sc/source/filter/oox/formulabase.cxx` (line numbers of the copy downloaded 2026-12-01) with the parameter macros of
// `sc/source/filter/excel/xlformula.cxx` lines 57-65, which carry the class: `VO VV VR VX` value (`'value'`), `VA` and `RA` array (`'array'`), `RO RR RX` reference taken whole (`'whole'`);
// the last parameter repeats past the list, and PARAMPAIRS repeats the last two as a pair. A row flagged (MACROCALL_NEW) is one of the post-2007 functions, whose classes are LibreOffice's own
// (formulabase.cxx: "FIXME: BIFF12 function identifiers available? Where to obtain?"): used where they leave the entry as it is, and for the twins IFNA and MODE.SNGL; elsewhere 'unverified'.
// `IF` and `CHOOSE` are `R { VO, RO }`: their branches are 'result' (derived from the return class, see the header of arg-classes.ts). Microsoft's pages were not used.
// None of it was checked against Excel itself.
const ORACLE: Array<[string, Array<[string, string, string[], string[]?]>]> = [
  ['math', [
    ['SUM', 'formulabase.cxx:240 SUM { RX }', ['whole'], ['whole']],
    ['AVERAGE', 'formulabase.cxx:241 AVERAGE { RX }', ['whole'], ['whole']],
    ['COUNT', 'formulabase.cxx:236 COUNT { RX }', ['whole'], ['whole']],
    ['COUNTA', 'formulabase.cxx:358 COUNTA { RX }', ['whole'], ['whole']],
    ['MAX', 'formulabase.cxx:243 MAX { RX }', ['whole'], ['whole']],
    ['MIN', 'formulabase.cxx:242 MIN { RX }', ['whole'], ['whole']],
    ['PRODUCT', 'formulabase.cxx:359 PRODUCT { RX }', ['whole'], ['whole']],
    ['SUMSQ', 'formulabase.cxx:493 SUMSQ { RX }', ['whole'], ['whole']],
    ['GCD', 'formulabase.cxx:597 GCD { RX } EXTERNAL | INTERNAL', ['whole'], ['whole']],
    ['LCM', 'formulabase.cxx:599 LCM { RX } EXTERNAL | INTERNAL', ['whole'], ['whole']],
    ['COUNTBLANK', 'formulabase.cxx:623 COUNTBLANK { RO }', ['whole']],
    ['SUMPRODUCT', 'formulabase.cxx:412 SUMPRODUCT { VA }', ['array'], ['array']],
    ['SUMX2MY2', 'formulabase.cxx:476 SUMX2MY2 { VA }', ['array', 'array']],
    ['SUMX2PY2', 'formulabase.cxx:477 SUMX2PY2 { VA }', ['array', 'array']],
    ['SUMXMY2', 'formulabase.cxx:475 SUMXMY2 { VA }', ['array', 'array']],
    ['SUMIF', 'formulabase.cxx:621 SUMIF { RO, VR, RO }', ['whole', 'value', 'whole']],
    ['SUMIFS', 'formulabase.cxx:681 SUMIFS { RO, RO, VR } MACROCALL | PARAMPAIRS', ['whole', 'whole', 'value'], ['whole', 'value']],
    ['COUNTIF', 'formulabase.cxx:622 COUNTIF { RO, VR }', ['whole', 'value']],
    ['COUNTIFS', 'formulabase.cxx:680 COUNTIFS { RO, VR } MACROCALL | PARAMPAIRS', ['whole', 'value'], ['whole', 'value']],
    ['AVERAGEIF', 'formulabase.cxx:682 AVERAGEIF { RO, VR, RO } MACROCALL', ['whole', 'value', 'whole']],
    ['AVERAGEIFS', 'formulabase.cxx:683 AVERAGEIFS { RO, RO, VR } MACROCALL | PARAMPAIRS', ['whole', 'whole', 'value'], ['whole', 'value']],
    ['SUBTOTAL', 'formulabase.cxx:620 SUBTOTAL { VR, RO }', ['value', 'whole'], ['whole']],
    ['AGGREGATE', 'formulabase.cxx:765 AGGREGATE { VR, RO } (MACROCALL_NEW)', ['value', 'unverified', 'unverified'], ['unverified']],
    ['MAXIFS', 'formulabase.cxx:866 MAXIFS { VO, RO } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified'], ['unverified', 'unverified']],
    ['MINIFS', 'formulabase.cxx:865 MINIFS { VO, RO } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified'], ['unverified', 'unverified']],
    ['ABS', 'formulabase.cxx:264 ABS { VR }', ['value']],
    ['SIGN', 'formulabase.cxx:266 SIGN { VR }', ['value']],
    ['INT', 'formulabase.cxx:265 INT { VR }', ['value']],
    ['TRUNC', 'formulabase.cxx:394 TRUNC { VR }', ['value', 'value']],
    ['ROUND', 'formulabase.cxx:267 ROUND { VR }', ['value', 'value']],
    ['ROUNDUP', 'formulabase.cxx:403 ROUNDUP { VR }', ['value', 'value']],
    ['ROUNDDOWN', 'formulabase.cxx:404 ROUNDDOWN { VR }', ['value', 'value']],
    ['MROUND', 'formulabase.cxx:546 MROUND { RR } EXTERNAL', ['whole', 'whole']],
    ['CEILING', 'formulabase.cxx:460 CEILING { VR }', ['value', 'value']],
    ['FLOOR', 'formulabase.cxx:457 FLOOR { VR }', ['value', 'value']],
    ['MOD', 'formulabase.cxx:279 MOD { VR }', ['value', 'value']],
    ['POWER', 'formulabase.cxx:617 POWER { VR }', ['value', 'value']],
    ['SQRT', 'formulabase.cxx:260 SQRT { VR }', ['value']],
    ['EXP', 'formulabase.cxx:261 EXP { VR }', ['value']],
    ['LN', 'formulabase.cxx:262 LN { VR }', ['value']],
    ['LOG', 'formulabase.cxx:326 LOG { VR }', ['value', 'value']],
    ['LOG10', 'formulabase.cxx:263 LOG10 { VR }', ['value']],
    ['RAND', 'formulabase.cxx:300 RAND {} VOLATILE', []],
    ['RANDBETWEEN', 'formulabase.cxx:588 RANDBETWEEN { RR } VOLATILE | EXTERNAL', ['whole', 'whole']],
    ['SIN', 'formulabase.cxx:251 SIN { VR }', ['value']],
    ['COS', 'formulabase.cxx:253 COS { VR }', ['value']],
    ['TAN', 'formulabase.cxx:255 TAN { VR }', ['value']],
    ['ASIN', 'formulabase.cxx:320 ASIN { VR }', ['value']],
    ['ACOS', 'formulabase.cxx:321 ACOS { VR }', ['value']],
    ['ATAN', 'formulabase.cxx:257 ATAN { VR }', ['value']],
    ['ATAN2', 'formulabase.cxx:319 ATAN2 { VR }', ['value', 'value']],
    ['SINH', 'formulabase.cxx:413 SINH { VR }', ['value']],
    ['COSH', 'formulabase.cxx:415 COSH { VR }', ['value']],
    ['TANH', 'formulabase.cxx:417 TANH { VR }', ['value']],
    ['ASINH', 'formulabase.cxx:419 ASINH { VR }', ['value']],
    ['ACOSH', 'formulabase.cxx:420 ACOSH { VR }', ['value']],
    ['ATANH', 'formulabase.cxx:421 ATANH { VR }', ['value']],
    ['PI', 'formulabase.cxx:259 PI {}', []],
    ['RADIANS', 'formulabase.cxx:618 RADIANS { VR }', ['value']],
    ['DEGREES', 'formulabase.cxx:619 DEGREES { VR }', ['value']],
    ['FACT', 'formulabase.cxx:360 FACT { VR }', ['value']],
    ['FACTDOUBLE', 'formulabase.cxx:539 FACTDOUBLE { RR } EXTERNAL', ['whole']],
    ['COMBIN', 'formulabase.cxx:448 COMBIN { VR }', ['value', 'value']],
    ['PERMUT', 'formulabase.cxx:471 PERMUT { VR }', ['value', 'value']],
    ['EVEN', 'formulabase.cxx:451 EVEN { VR }', ['value']],
    ['ODD', 'formulabase.cxx:470 ODD { VR }', ['value']],
    ['ISEVEN', 'formulabase.cxx:544 ISEVEN { RR } EXTERNAL | INTERNAL', ['whole']],
    ['ISODD', 'formulabase.cxx:545 ISODD { RR } EXTERNAL | INTERNAL', ['whole']],
    ['CEILING.MATH', 'formulabase.cxx:798 CEILING.MATH { VR } (MACROCALL_NEW)', ['value', 'value', 'value']],
    ['FLOOR.MATH', 'formulabase.cxx:809 FLOOR.MATH { VR } (MACROCALL_NEW)', ['value', 'value', 'value']],
    ['SQRTPI', 'formulabase.cxx:540 SQRTPI { RR } EXTERNAL', ['whole']],
    ['QUOTIENT', 'formulabase.cxx:541 QUOTIENT { RR } EXTERNAL', ['whole', 'whole']],
  ]],
  ['logical', [
    ['AND', 'formulabase.cxx:276 AND { RX }', ['whole'], ['whole']],
    ['OR', 'formulabase.cxx:277 OR { RX }', ['whole'], ['whole']],
    ['XOR', 'formulabase.cxx:843 XOR { RX } (MACROCALL_NEW)', ['whole'], ['whole']],
    ['NOT', 'formulabase.cxx:278 NOT { VR }', ['value']],
    ['TRUE', 'formulabase.cxx:274 TRUE {}', []],
    ['FALSE', 'formulabase.cxx:275 FALSE {}', []],
    ['IF', 'formulabase.cxx:237 IF { VO, RO }; returns R: branches pass through', ['value', 'result', 'result']],
    ['IFERROR', 'formulabase.cxx:679 IFERROR { VO, RO } MACROCALL; xlformula.cxx:403 ocIfError { VO, RO }', ['value', 'whole']],
    ['IFNA', 'formulabase.cxx:818 IFNA { VO, RO } (MACROCALL_NEW); xlformula.cxx:553 ocIfNA { VO, RO }, the same row as IFERROR', ['value', 'whole']],
    ['IFS', 'formulabase.cxx:863 IFS { VO, RO } (MACROCALL_NEW)', ['unverified', 'unverified'], ['unverified', 'unverified']],
    ['SWITCH', 'formulabase.cxx:864 SWITCH { VO, RO } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified'], ['unverified', 'unverified']],
  ]],
  ['text', [
    ['CONCAT', 'formulabase.cxx:861 CONCAT { VR } (MACROCALL_NEW)', ['unverified'], ['unverified']],
    ['CONCATENATE', 'formulabase.cxx:616 CONCATENATE { VR }', ['value'], ['value']],
    ['TEXTJOIN', 'formulabase.cxx:862 TEXTJOIN { VR } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified'], ['unverified']],
    ['LEFT', 'formulabase.cxx:331 LEFT { VR }', ['value', 'value']],
    ['RIGHT', 'formulabase.cxx:332 RIGHT { VR }', ['value', 'value']],
    ['MID', 'formulabase.cxx:271 MID { VR }', ['value', 'value', 'value']],
    ['LEN', 'formulabase.cxx:272 LEN { VR }', ['value']],
    ['FIND', 'formulabase.cxx:338 FIND { VR }', ['value', 'value', 'value']],
    ['SEARCH', 'formulabase.cxx:316 SEARCH { VR }', ['value', 'value', 'value']],
    ['SUBSTITUTE', 'formulabase.cxx:336 SUBSTITUTE { VR }', ['value', 'value', 'value', 'value']],
    ['REPLACE', 'formulabase.cxx:335 REPLACE { VR }', ['value', 'value', 'value', 'value']],
    ['UPPER', 'formulabase.cxx:329 UPPER { VR }', ['value']],
    ['LOWER', 'formulabase.cxx:328 LOWER { VR }', ['value']],
    ['PROPER', 'formulabase.cxx:330 PROPER { VR }', ['value']],
    ['TRIM', 'formulabase.cxx:334 TRIM { VR }', ['value']],
    ['TEXT', 'formulabase.cxx:288 TEXT { VR }', ['value', 'value']],
    ['VALUE', 'formulabase.cxx:273 VALUE { VR }', ['value']],
    ['REPT', 'formulabase.cxx:270 REPT { VR }', ['value', 'value']],
    ['CHAR', 'formulabase.cxx:327 CHAR { VR }', ['value']],
    ['CODE', 'formulabase.cxx:337 CODE { VR }', ['value']],
    ['EXACT', 'formulabase.cxx:333 EXACT { VR }', ['value', 'value']],
    ['CLEAN', 'formulabase.cxx:352 CLEAN { VR }', ['value']],
    ['NUMBERVALUE', 'formulabase.cxx:830 NUMBERVALUE { VR } (MACROCALL_NEW)', ['value', 'value', 'value']],
    ['UNICHAR', 'formulabase.cxx:840 UNICHAR { VR } (MACROCALL_NEW)', ['value']],
    ['UNICODE', 'formulabase.cxx:841 UNICODE { VR } (MACROCALL_NEW)', ['value']],
    ['FIXED', 'formulabase.cxx:436 FIXED { VR }', ['value', 'value', 'value']],
    ['DOLLAR', 'formulabase.cxx:249 DOLLAR { VR }', ['value', 'value']],
    ['BASE', 'formulabase.cxx:791 BASE { VR } (MACROCALL_NEW)', ['value', 'value', 'value']],
    ['DECIMAL', 'formulabase.cxx:806 DECIMAL { VR } (MACROCALL_NEW)', ['value', 'value']],
    ['ROMAN', 'formulabase.cxx:628 ROMAN { VR }', ['value', 'value']],
    ['ARABIC', 'formulabase.cxx:790 ARABIC { VR } (MACROCALL_NEW)', ['value']],
    ['T', 'formulabase.cxx:344 T { RO }', ['whole']],
  ]],
  ['lookup', [
    ['VLOOKUP', 'formulabase.cxx:613 VLOOKUP { VV, RO, RO, VV }', ['value', 'whole', 'whole', 'value']],
    ['HLOOKUP', 'formulabase.cxx:612 HLOOKUP { VV, RO, RO, VV }', ['value', 'whole', 'whole', 'value']],
    ['MATCH', 'formulabase.cxx:301 MATCH { VR, RX, RR }', ['value', 'whole', 'whole']],
    ['LOOKUP', 'formulabase.cxx:268 LOOKUP { VR, RA }', ['value', 'array', 'array']],
    ['INDEX', 'formulabase.cxx:269 INDEX { RA, VV }', ['array', 'value', 'value']],
    ['CHOOSE', 'formulabase.cxx:322 CHOOSE { VO, RO }; returns R: values pass through', ['value', 'result'], ['result']],
    ['ROWS', 'formulabase.cxx:313 ROWS { RO }', ['whole']],
    ['COLUMNS', 'formulabase.cxx:314 COLUMNS { RO }', ['whole']],
    ['ADDRESS', 'formulabase.cxx:407 ADDRESS { VR }', ['value', 'value', 'value', 'value', 'value']],
    ['HYPERLINK', 'formulabase.cxx:646 HYPERLINK { VV, VO }', ['value', 'value']],
    ['XLOOKUP', 'formulabase.cxx:879 XLOOKUP { VR, VA, VR } (MACROCALL_NEW)', ['unverified', 'array', 'unverified', 'unverified', 'unverified', 'unverified']],
    ['XMATCH', 'formulabase.cxx:880 XMATCH { VR, VA } (MACROCALL_NEW)', ['unverified', 'array', 'unverified', 'unverified']],
  ]],
  ['stats', [
    ['MEDIAN', 'formulabase.cxx:411 MEDIAN { RX }', ['whole'], ['whole']],
    ['MODE', 'formulabase.cxx:502 MODE { VA }', ['array'], ['array']],
    ['MODE.SNGL', 'formulabase.cxx:757 MODE.SNGL { VA } (MACROCALL_NEW); the row of MODE (formulabase.cxx:502 { VA })', ['array'], ['array']],
    ['VAR', 'formulabase.cxx:286 VAR { RX }', ['whole'], ['whole']],
    ['VARP', 'formulabase.cxx:364 VARP { RX }', ['whole'], ['whole']],
    ['VAR.S', 'formulabase.cxx:713 VAR.S { RX } (MACROCALL_NEW)', ['whole'], ['whole']],
    ['VAR.P', 'formulabase.cxx:712 VAR.P { RX } (MACROCALL_NEW)', ['whole'], ['whole']],
    ['STDEV', 'formulabase.cxx:248 STDEV { RX }', ['whole'], ['whole']],
    ['STDEVP', 'formulabase.cxx:363 STDEVP { RX }', ['whole'], ['whole']],
    ['STDEV.S', 'formulabase.cxx:711 STDEV.S { RX } (MACROCALL_NEW)', ['whole'], ['whole']],
    ['STDEV.P', 'formulabase.cxx:710 STDEV.P { RX } (MACROCALL_NEW)', ['whole'], ['whole']],
    ['GEOMEAN', 'formulabase.cxx:491 GEOMEAN { RX }', ['whole'], ['whole']],
    ['PERCENTILE', 'formulabase.cxx:500 PERCENTILE { RX, VR }', ['whole', 'value']],
    ['PERCENTILE.INC', 'formulabase.cxx:749 PERCENTILE.INC { RX, VR } (MACROCALL_NEW)', ['whole', 'value']],
    ['PERCENTILE.EXC', 'formulabase.cxx:753 PERCENTILE.EXC { RX, VR } (MACROCALL_NEW)', ['whole', 'value']],
    ['QUARTILE', 'formulabase.cxx:499 QUARTILE { RX, VR }', ['whole', 'value']],
    ['QUARTILE.INC', 'formulabase.cxx:751 QUARTILE.INC { RX, VR } (MACROCALL_NEW)', ['whole', 'value']],
    ['QUARTILE.EXC', 'formulabase.cxx:755 QUARTILE.EXC { RX, VR } (MACROCALL_NEW)', ['whole', 'value']],
    ['LARGE', 'formulabase.cxx:497 LARGE { RX, VR }', ['whole', 'value']],
    ['SMALL', 'formulabase.cxx:498 SMALL { RX, VR }', ['whole', 'value']],
    ['RANK', 'formulabase.cxx:437 RANK { VR, RO, VR }', ['value', 'whole', 'value']],
    ['RANK.EQ', 'formulabase.cxx:752 RANK.EQ { VR, RO, VR } (MACROCALL_NEW)', ['value', 'whole', 'value']],
    ['CORREL', 'formulabase.cxx:479 CORREL { VA }', ['array', 'array']],
    ['COVAR', 'formulabase.cxx:480 COVAR { VA }', ['array', 'array']],
    ['SLOPE', 'formulabase.cxx:487 SLOPE { VA }', ['array', 'array']],
    ['INTERCEPT', 'formulabase.cxx:483 INTERCEPT { VA }', ['array', 'array']],
    ['RSQ', 'formulabase.cxx:485 RSQ { VA }', ['array', 'array']],
    ['FORECAST', 'formulabase.cxx:481 FORECAST { VR, VA }', ['value', 'array', 'array']],
    ['FORECAST.LINEAR', 'formulabase.cxx:860 FORECAST.LINEAR { VR, VA } (MACROCALL_NEW)', ['value', 'array', 'array']],
    ['FREQUENCY', 'formulabase.cxx:439 FREQUENCY { RA }', ['array', 'array']],
  ]],
  ['date', [
    ['TODAY', 'formulabase.cxx:409 TODAY {} VOLATILE', []],
    ['NOW', 'formulabase.cxx:311 NOW {} VOLATILE', []],
    ['DATE', 'formulabase.cxx:302 DATE { VR }', ['value', 'value', 'value']],
    ['TIME', 'formulabase.cxx:303 TIME { VR }', ['value', 'value', 'value']],
    ['YEAR', 'formulabase.cxx:306 YEAR { VR }', ['value']],
    ['MONTH', 'formulabase.cxx:305 MONTH { VR }', ['value']],
    ['DAY', 'formulabase.cxx:304 DAY { VR }', ['value']],
    ['HOUR', 'formulabase.cxx:308 HOUR { VR }', ['value']],
    ['MINUTE', 'formulabase.cxx:309 MINUTE { VR }', ['value']],
    ['SECOND', 'formulabase.cxx:310 SECOND { VR }', ['value']],
    ['WEEKDAY', 'formulabase.cxx:611 WEEKDAY { VR }', ['value', 'value']],
    ['WEEKNUM', 'formulabase.cxx:589 WEEKNUM { RR } EXTERNAL', ['whole', 'whole']],
    ['EDATE', 'formulabase.cxx:573 EDATE { RR } EXTERNAL', ['whole', 'whole']],
    ['EOMONTH', 'formulabase.cxx:574 EOMONTH { RR } EXTERNAL', ['whole', 'whole']],
    ['DATEDIF', 'formulabase.cxx:625 DATEDIF { VR }', ['value', 'value', 'value']],
    ['NETWORKDAYS', 'formulabase.cxx:596 NETWORKDAYS { RR, RR, RX, C } EXTERNAL | INTERNAL', ['whole', 'whole', 'whole']],
    ['WORKDAY', 'formulabase.cxx:595 WORKDAY { RR, RR, RX, C } EXTERNAL', ['whole', 'whole', 'whole']],
    ['DATEVALUE', 'formulabase.cxx:346 DATEVALUE { VR }', ['value']],
    ['TIMEVALUE', 'formulabase.cxx:347 TIMEVALUE { VR }', ['value']],
    ['DAYS', 'formulabase.cxx:805 DAYS { VR } (MACROCALL_NEW)', ['value', 'value']],
    ['DAYS360', 'formulabase.cxx:614 DAYS360 { VR }', ['value', 'value', 'value']],
    ['YEARFRAC', 'formulabase.cxx:575 YEARFRAC { RR } EXTERNAL', ['whole', 'whole', 'whole']],
    ['ISOWEEKNUM', 'formulabase.cxx:828 ISOWEEKNUM { VR } (MACROCALL_NEW)', ['value']],
    ['WORKDAY.INTL', 'formulabase.cxx:686 WORKDAY.INTL { VR, VR, VR, RX } MACROCALL', ['value', 'value', 'value', 'whole']],
    ['NETWORKDAYS.INTL', 'formulabase.cxx:685 NETWORKDAYS.INTL { VR, VR, VR, RX } MACROCALL', ['value', 'value', 'value', 'whole']],
  ]],
  ['information', [
    ['ISBLANK', 'formulabase.cxx:343 ISBLANK { VR }', ['value']],
    ['ISNUMBER', 'formulabase.cxx:342 ISNUMBER { VR }', ['value']],
    ['ISTEXT', 'formulabase.cxx:341 ISTEXT { VR }', ['value']],
    ['ISLOGICAL', 'formulabase.cxx:368 ISLOGICAL { VR }', ['value']],
    ['ISERROR', 'formulabase.cxx:239 ISERROR { VR }', ['value']],
    ['ISERR', 'formulabase.cxx:340 ISERR { VR }', ['value']],
    ['ISNA', 'formulabase.cxx:238 ISNA { VR }', ['value']],
    ['TYPE', 'formulabase.cxx:318 TYPE { VX }', ['value']],
    ['ERROR.TYPE', 'formulabase.cxx:440 ERROR.TYPE { VR }', ['value']],
    ['NA', 'formulabase.cxx:246 NA {}', []],
    ['N', 'formulabase.cxx:345 N { RO }', ['whole']],
    ['ISNONTEXT', 'formulabase.cxx:362 ISNONTEXT { VR }', ['value']],
  ]],
  ['financial', [
    ['PMT', 'formulabase.cxx:296 PMT { VR }', ['value', 'value', 'value', 'value', 'value']],
    ['FV', 'formulabase.cxx:294 FV { VR }', ['value', 'value', 'value', 'value', 'value']],
    ['PV', 'formulabase.cxx:293 PV { VR }', ['value', 'value', 'value', 'value', 'value']],
    ['NPER', 'formulabase.cxx:295 NPER { VR }', ['value', 'value', 'value', 'value', 'value']],
    ['RATE', 'formulabase.cxx:297 RATE { VR }', ['value', 'value', 'value', 'value', 'value', 'value']],
    ['NPV', 'formulabase.cxx:247 NPV { VR, RX }', ['value', 'whole'], ['whole']],
    ['IRR', 'formulabase.cxx:299 IRR { RA, VR }', ['array', 'value']],
    ['IPMT', 'formulabase.cxx:356 IPMT { VR }', ['value', 'value', 'value', 'value', 'value', 'value']],
    ['PPMT', 'formulabase.cxx:357 PPMT { VR }', ['value', 'value', 'value', 'value', 'value', 'value']],
    ['XNPV', 'formulabase.cxx:554 XNPV { RR, RX, RX } EXTERNAL', ['whole', 'whole', 'whole']],
    ['XIRR', 'formulabase.cxx:553 XIRR { RX, RX, RR } EXTERNAL', ['whole', 'whole', 'whole']],
    ['MIRR', 'formulabase.cxx:298 MIRR { RA, VR }', ['array', 'value', 'value']],
    ['SLN', 'formulabase.cxx:348 SLN { VR }', ['value', 'value', 'value']],
    ['SYD', 'formulabase.cxx:349 SYD { VR }', ['value', 'value', 'value', 'value']],
    ['DDB', 'formulabase.cxx:350 DDB { VR }', ['value', 'value', 'value', 'value', 'value']],
    ['EFFECT', 'formulabase.cxx:570 EFFECT { RR } EXTERNAL | INTERNAL', ['whole', 'whole']],
    ['NOMINAL', 'formulabase.cxx:569 NOMINAL { RR } EXTERNAL | INTERNAL', ['whole', 'whole']],
    ['RRI', 'formulabase.cxx:834 RRI { VR } (MACROCALL_NEW)', ['value', 'value', 'value']],
    ['PDURATION', 'formulabase.cxx:831 PDURATION { VR } (MACROCALL_NEW)', ['value', 'value', 'value']],
    ['ISPMT', 'formulabase.cxx:624 ISPMT { VR }', ['value', 'value', 'value', 'value']],
    ['FVSCHEDULE', 'formulabase.cxx:600 FVSCHEDULE { RR, RX } EXTERNAL', ['whole', 'whole']],
  ]],
  ['reference', [
    ['ROW', 'formulabase.cxx:244 ROW { RO }', ['whole']],
    ['COLUMN', 'formulabase.cxx:245 COLUMN { RO }', ['whole']],
    ['OFFSET', 'formulabase.cxx:315 OFFSET { RO, VR } VOLATILE; returns R but of another range than its argument: the reference is whole', ['whole', 'value', 'value', 'value', 'value']],
    ['INDIRECT', 'formulabase.cxx:351 INDIRECT { VR } VOLATILE', ['value', 'value']],
    ['ISREF', 'formulabase.cxx:325 ISREF { RX }', ['whole']],
    ['ISFORMULA', 'formulabase.cxx:827 ISFORMULA { RO } (MACROCALL_NEW)', ['whole']],
    ['CELL', 'formulabase.cxx:339 CELL { VV, RO } VOLATILE', ['value', 'whole']],
  ]],
  ['array', [
    ['SEQUENCE', 'formulabase.cxx:884 SEQUENCE { VO } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified', 'unverified']],
    ['UNIQUE', 'formulabase.cxx:886 UNIQUE { VO } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified']],
    ['SORT', 'formulabase.cxx:882 SORT { VO } (MACROCALL_NEW)', ['unverified', 'unverified', 'unverified', 'unverified']],
    ['SORTBY', 'formulabase.cxx:883 SORTBY { RO, RO, VR } (MACROCALL_NEW) | PARAMPAIRS', ['unverified', 'unverified', 'unverified'], ['unverified', 'unverified']],
    ['FILTER', 'formulabase.cxx:881 FILTER { VR, VA } (MACROCALL_NEW)', ['unverified', 'array', 'unverified']],
    ['SPLIT', 'not in LibreOffice\'s tables (not an Excel function): UNVERIFIED', ['unverified', 'unverified', 'unverified', 'unverified']],
    ['TRANSPOSE', 'formulabase.cxx:317 TRANSPOSE { VO }: LibreOffice says a value, the safe side is no @ (UNVERIFIED, see arg-classes.ts)', ['unverified']],
  ]],
];

type Word = 'value' | 'whole' | 'array' | 'result' | 'unverified';
const oracleRows: Array<[string, number, Word, string]> = [];
for (const [, family] of ORACLE) {
  for (const [name, source, fixed, repeat] of family) {
    fixed.forEach((w, i) => oracleRows.push([name, i, w as Word, source]));
    // the group that repeats: its first two turns
    if (repeat) for (let turn = 0; turn < 2; turn++) repeat.forEach((w, i) => oracleRows.push([name, fixed.length + turn * repeat.length + i, w as Word, source]));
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
  unverified: { bare: false, arithmetic: false, insideSum: false },
  result: { bare: true, arithmetic: true, insideSum: false },
};

describe('the oracle of argument classes', () => {
  it('has a row for every function of the catalog and for no other, with as many arguments as the catalog lists', () => {
    const catalog = getAllFunctionDocs();
    expect(ORACLE.flatMap(([, family]) => family.map(([name]) => name)).sort()).toEqual(catalog.map((d) => d.name).sort());
    for (const [family, rows] of ORACLE) {
      for (const [name, , fixed, repeat] of rows) {
        const doc = catalog.find((d) => d.name === name) as (typeof catalog)[number];
        expect(doc.category).toBe(family);
        expect(doc.args.length === fixed.length || (repeat !== undefined && doc.args.length === fixed.length + 1)).toBe(true);
      }
    }
  });

  it('gives every function a source: a row of LibreOffice\'s formulabase.cxx, or the words UNVERIFIED', () => {
    for (const [, family] of ORACLE) {
      for (const [name, source] of family) {
        expect(source).toMatch(/^formulabase\.cxx:\d+ [A-Z0-9.]+ (\{ [A-Z_, ]+ \}|\{\})|UNVERIFIED/);
        if (!source.startsWith('formulabase.cxx:')) expect(name).toBe('SPLIT');
      }
    }
  });

  it('marks as unverified exactly the positions of UNVERIFIED, and an unverified position adds no @ (unchanged from before S8b)', () => {
    const seen = new Set<string>();
    for (const [name, index, word] of oracleRows) {
      expect(isUnverified(name, index)).toBe(word === 'unverified');
      if (word === 'unverified') {
        seen.add(name);
        const call = `${name}(${Array.from({ length: index }, () => '1').join(',')}${index > 0 ? ',' : ''}A1:A3)`;
        expect(withImplicitIntersection(call)).toBe(call);
        expect(withImplicitIntersection(`SUM(${call})`)).toBe(`SUM(${call})`);
      }
    }
    expect([...seen].sort()).toEqual([...UNVERIFIED.keys()].sort());
  });

  it.each(oracleRows)('%s argument %i: %s', (name, index, word) => {
    expect(probe(name, index)).toEqual(EXPECTED[word]);
  });
});
