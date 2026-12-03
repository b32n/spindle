// How each built-in function takes its arguments, for Excel's implicit intersection in a legacy formula (one the file saved without the array
// mark): what Excel does with a range, or an expression over ranges, in an argument depends on the parameter.
//
// Four classes (`s`, `r`, `a`, `p`):
//   s  a value: a range given here is intersected with the formula's row or column (`LEN(A1:A3)` in F2 is LEN(A2), in F5 `#VALUE!`), and so is
//      every range operand of an operator or call inside it (`IF(A1:A3>1,1,0)`)
//   r  a reference (or list of references) the function reads whole: a bare range passes as it is (`SUM(A1:A3)`), but an expression over a range is
//      worked out in a value context, so each range operand in it is intersected (`SUM(A1:A3*2)` in F2 is SUM(A2*2): the classic function
//      that needs Ctrl+Shift+Enter)
//   a  an array: the whole argument, and everything inside it, is worked out as an array (`SUMPRODUCT(A1:A3*2)`, `INDEX(A1:A3*2,2)`, `LOOKUP(2,1/(A1:A3<>""),B1:B3)`)
//   p  the argument is passed through as the result of the call: it has the class of the call's own place (`IF`'s branches, `CHOOSE`'s values:
//      `SUM(CHOOSE(1,A1:A3,B1:B3))` sums the range, `LEN(CHOOSE(1,A1:A3,B1:B3))` intersects it)
//
// A spec is the classes of the leading arguments, then `+` and the classes of the group that repeats for the rest (`sr+r`: a value and a reference, then more
// references; `rrs+rs` is SUMIFS: a range, a criteria range and criterion, then pairs). An argument the spec does not reach is an array (nothing is intersected).
//
// SOURCE of every class: the parameter tables of LibreOffice's Excel filters, which carry a token class per parameter for the Excel file format (LibreOffice's, not checked against Excel: no run in Excel was done; downloaded 2026-12-01, both
// files of LibreOffice's `sc/source/filter`):
//   - `excel/xlformula.cxx` (the third field of the macros at lines 57-65: `VO VV VA VR VX` have it `true`, a value parameter, which LibreOffice's table says takes one value, so the import intersects a range in a legacy
//     formula; `RO RA RR RX` have it `false`, a reference parameter, taken whole; `VA` and `RA` convert to an array: `a`), described in `excel/xlformula.hxx` (`XclFuncParamConv`);
//   - `oox/formulabase.cxx`, which holds the same macros per function name (the rows are what the tests cite: `formulabase.cxx:<line> NAME { params }`).
// A function's last parameter entry repeats for the arguments past the list, and `FuncFlags::PARAMPAIRS` repeats the last two as a pair (`COUNTIFS`, `SUMIFS`).
// The mapping to this file: value parameter (not `VA`) is `s`; `RO RR RX` are `r`; `VA` and `RA` are `a`. Where the function returns a reference (`R` in the
// table: `IF` and `CHOOSE` are `R { VO, RO }`) and hands one of its arguments back as that result, the argument is `p`: `xlformula.hxx` says such a function
// "may return VAL or ARR class instead due to the VALTYPE data type of the parent function parameter" (`ABS(INDIRECT("A1"))`), so the branch it returns is
// converted where its call sits. That reading (the result of `IF` and `CHOOSE` is one of their arguments) is derived from the table, not a table entry. `OFFSET` and
// `INDEX` also return references, but of a different range than the argument, so `OFFSET`'s first parameter (`RO`) is `r`.
// Microsoft's function reference pages ("<name> function", "Guidelines and examples of array formulas", "Implicit intersection operator: @") were not used: they give
// the types of arguments, not which a legacy formula intersects.
//
// WHERE LIBREOFFICE'S CLASS IS NOT USED, and the entry stays `a` (nothing is intersected: unchanged from before S8b), the position is listed in `UNVERIFIED`:
//   - the functions Excel added after 2007 and that LibreOffice maps with `FuncFlags::MACROCALL_NEW` and `/* FIXME: BIFF12 function identifiers available? Where to obtain? */`
//     (formulabase.cxx, tables 2010 to 2024): its classes there are LibreOffice's own, with no Excel identifier to check against, and for the dynamic-array functions they
//     would intersect where Excel's own use is to give a range (`TEXTJOIN(",",1,A1:A3)` as `{ VR }`, `FILTER(A1:A3,...)` as `{ VR, VA }`). They are used only where they leave the
//     entry as it is (an `a` position that is `VA`), or for the renamed twin of a function whose classic row says the same (`IFNA` is `IFERROR`, `MODE.SNGL` is `MODE`);
//     the others of the family (STDEV.S, CEILING.MATH, ISOWEEKNUM ...) agree with the table and have a row of their own;
//   - TRANSPOSE: LibreOffice's row `TRANSPOSE { VO }` (formulabase.cxx:317; `V` is a value, but the `A` before it is the return class, and Excel's own functions that take an array are array class,
//     as is `MMULT { VA }` here). The first S8b round read it as a value; the safe side is no `@`: a legacy `{=TRANSPOSE(A1:A3)}` always has `t="array"` (so it is never rewritten, whatever the class),
//     and only a cell without the array mark is affected, where nothing is added, as before S8b. Pending the same Excel check;
//   - SPLIT: not an Excel function (the file's result is `#NAME?`) and not in LibreOffice's table.
// DECISION (Bharat, 2026-12-03, option a): these positions stay as before S8b (no `@`) and are PENDING a check in real Excel (a verification pack is being run in
// desktop Excel 365); a follow-up PR adjusts the classes if Excel shows an `@` there. The same run spot-checks the add-in `{ RR }` functions that pass a bare range
// through and the `IF`/`CHOOSE` derivation. The list is `UNVERIFIED` below and in `documentation/sheets/core/formulas.md`.

export type ArgClass = 's' | 'r' | 'a' | 'p';

/** Math, trig and rounding. Source: formulabase.cxx rows with the same macros as xlformula.cxx: `SUM { RX }` and the other aggregates (`RX`: references), `SUMPRODUCT { VA }`, `SUMX2MY2 { VA }` (arrays), `SUMIF { RO, VR, RO }`, `SUMIFS { RO, RO, VR }` and `COUNTIFS { RO, VR }` with PARAMPAIRS, `SUBTOTAL { VR, RO }`, `ABS { VR }`, `ROUND { VR }` and the other scalar functions (`VR`: values); the Analysis functions (`MROUND`, `QUOTIENT`, `RANDBETWEEN`, `FACTDOUBLE`, `SQRTPI`, `ISEVEN`, `ISODD`: FuncFlags::EXTERNAL) are `{ RR }`, a reference class, so a bare range passes through. AGGREGATE, MAXIFS and MINIFS: see UNVERIFIED. */
const MATH: Record<string, string> = {
  SUM: 'r+r', AVERAGE: 'r+r', COUNT: 'r+r', COUNTA: 'r+r', MAX: 'r+r', MIN: 'r+r', PRODUCT: 'r+r', SUMSQ: 'r+r', GCD: 'r+r', LCM: 'r+r',
  COUNTBLANK: 'r', SUMPRODUCT: 'a+a', SUMX2MY2: 'aa', SUMX2PY2: 'aa', SUMXMY2: 'aa',
  SUMIF: 'rsr', SUMIFS: 'rrs+rs', COUNTIF: 'rs', COUNTIFS: 'rs+rs', AVERAGEIF: 'rsr', AVERAGEIFS: 'rrs+rs',
  SUBTOTAL: 'sr+r', AGGREGATE: 'saa+a',
  MAXIFS: 'aaa+aa', MINIFS: 'aaa+aa',
  ABS: 's', SIGN: 's', INT: 's', TRUNC: 'ss', ROUND: 'ss', ROUNDUP: 'ss', ROUNDDOWN: 'ss', MROUND: 'rr', CEILING: 'ss', FLOOR: 'ss', MOD: 'ss',
  POWER: 'ss', SQRT: 's', EXP: 's', LN: 's', LOG: 'ss', LOG10: 's', RAND: '', RANDBETWEEN: 'rr', SIN: 's', COS: 's', TAN: 's', ASIN: 's', ACOS: 's',
  ATAN: 's', ATAN2: 'ss', SINH: 's', COSH: 's', TANH: 's', ASINH: 's', ACOSH: 's', ATANH: 's', PI: '', RADIANS: 's', DEGREES: 's', FACT: 's',
  FACTDOUBLE: 'r', COMBIN: 'ss', PERMUT: 'ss', EVEN: 's', ODD: 's', ISEVEN: 'r', ISODD: 'r', 'CEILING.MATH': 'sss', 'FLOOR.MATH': 'sss',
  SQRTPI: 'r', QUOTIENT: 'rr',
};

/** Logical. Source: `IF { VO, RO }` and `CHOOSE { VO, RO }` return a reference (`R`): the test is a value, the branches pass through (`p`, see the header); `IFERROR { VO, RO }` (xlformula.cxx:403) and `IFNA { VO, RO }` (xlformula.cxx:553): a value, then a reference taken whole (`sr`); `AND`, `OR`, `XOR` `{ RX }`, `NOT { VR }`. IFS and SWITCH: see UNVERIFIED. */
const LOGICAL: Record<string, string> = {
  AND: 'r+r', OR: 'r+r', XOR: 'r+r', NOT: 's', TRUE: '', FALSE: '', IF: 'spp', IFERROR: 'sr', IFNA: 'sr', IFS: 'aa+aa', SWITCH: 'aaa+aa',
};

/** Text. Source: `LEN { VR }`, `LEFT { VR }` and the others (values; formulabase.cxx and xlformula.cxx), `CONCATENATE { VR }`, `T { RO }` (a reference). CONCAT and TEXTJOIN: see UNVERIFIED. */
const TEXT: Record<string, string> = {
  CONCAT: 'a+a', CONCATENATE: 's+s', TEXTJOIN: 'aaa+a', LEFT: 'ss', RIGHT: 'ss', MID: 'sss', LEN: 's', FIND: 'sss', SEARCH: 'sss', SUBSTITUTE: 'ssss',
  REPLACE: 'ssss', UPPER: 's', LOWER: 's', PROPER: 's', TRIM: 's', TEXT: 'ss', VALUE: 's', REPT: 'ss', CHAR: 's', CODE: 's', EXACT: 'ss', CLEAN: 's',
  NUMBERVALUE: 'sss', UNICHAR: 's', UNICODE: 's', FIXED: 'sss', DOLLAR: 'ss', BASE: 'sss', DECIMAL: 'ss', ROMAN: 'ss', ARABIC: 's',
  T: 'r',
};

/** Lookup. Source: `VLOOKUP { VV, RO, RO, VV }` and `HLOOKUP` (value, reference, reference, value), `MATCH { VR, RX, RR }`, `LOOKUP { VR, RA }` (value, then arrays), `INDEX { RA, VV }` (array, values), `ROWS { RO }`, `COLUMNS { RO }`, `ADDRESS { VR }`, `HYPERLINK { VV, VO }`. XLOOKUP and XMATCH: see UNVERIFIED. */
const LOOKUP: Record<string, string> = {
  VLOOKUP: 'srrs', HLOOKUP: 'srrs', MATCH: 'srr', LOOKUP: 'saa', INDEX: 'ass', CHOOSE: 'sp+p', ROWS: 'r', COLUMNS: 'r', ADDRESS: 'sssss', HYPERLINK: 'ss',
  XLOOKUP: 'aaaaaa', XMATCH: 'aaaa',
};

/** Statistics. Source: `MEDIAN`, `VAR`, `STDEV`, `GEOMEAN { RX }`; `MODE { VA }` (arrays; `MODE.SNGL` has the same row); `PERCENTILE { RX, VR }`, `LARGE { RO, VR }`, `RANK { VR, RO, VR }`; the paired functions `CORREL`, `COVAR`, `SLOPE`, `INTERCEPT`, `RSQ`, `FREQUENCY { VA }`, `FORECAST { VR, VA }`. */
const STATS: Record<string, string> = {
  MEDIAN: 'r+r', MODE: 'a+a', 'MODE.SNGL': 'a+a', VAR: 'r+r', VARP: 'r+r', 'VAR.S': 'r+r', 'VAR.P': 'r+r', STDEV: 'r+r', STDEVP: 'r+r', 'STDEV.S': 'r+r',
  'STDEV.P': 'r+r', GEOMEAN: 'r+r',
  PERCENTILE: 'rs', 'PERCENTILE.INC': 'rs', 'PERCENTILE.EXC': 'rs', QUARTILE: 'rs', 'QUARTILE.INC': 'rs', 'QUARTILE.EXC': 'rs', LARGE: 'rs', SMALL: 'rs',
  RANK: 'srs', 'RANK.EQ': 'srs',
  CORREL: 'aa', COVAR: 'aa', SLOPE: 'aa', INTERCEPT: 'aa', RSQ: 'aa', FORECAST: 'saa', 'FORECAST.LINEAR': 'saa', FREQUENCY: 'aa',
};

/** Date and time. Source: `YEAR { VR }`, `DATE { VR }` and the others (values); `NETWORKDAYS { RR, RR, RX }` and `WORKDAY` (`FuncFlags::EXTERNAL`: references, holidays included), `EDATE`, `EOMONTH`, `WEEKNUM`, `YEARFRAC { RR }` (EXTERNAL: a reference class, so a bare range passes through); `WORKDAY.INTL { VR, VR, VR, RX }` and `NETWORKDAYS.INTL { VR, VR, RO, RO }` (the holidays are references). */
const DATE: Record<string, string> = {
  TODAY: '', NOW: '', DATE: 'sss', TIME: 'sss', YEAR: 's', MONTH: 's', DAY: 's', HOUR: 's', MINUTE: 's', SECOND: 's', WEEKDAY: 'ss', WEEKNUM: 'rr',
  EDATE: 'rr', EOMONTH: 'rr', DATEDIF: 'sss', NETWORKDAYS: 'rrr', WORKDAY: 'rrr', DATEVALUE: 's', TIMEVALUE: 's', DAYS: 'ss', DAYS360: 'sss',
  YEARFRAC: 'rrr', ISOWEEKNUM: 's', 'WORKDAY.INTL': 'sssr', 'NETWORKDAYS.INTL': 'sssr',
};

/** Information. Source: `ISBLANK { VR }`, `ISNUMBER { VR }`, `ISERROR { VR }`, `ISNA { VR }` and the other IS functions (values: `ISBLANK(A1:A3)` is ISBLANK of one cell in a legacy formula), `TYPE { VR }`, `N { RO }` (a reference). */
const INFORMATION: Record<string, string> = {
  ISBLANK: 's', ISNUMBER: 's', ISTEXT: 's', ISLOGICAL: 's', ISERROR: 's', ISERR: 's', ISNA: 's', TYPE: 's', 'ERROR.TYPE': 's', NA: '', N: 'r', ISNONTEXT: 's',
};

/** Financial. Source: `PMT`, `FV`, `PV`, `NPER`, `RATE { VR }` (values), `NPV { VR, RX }`, `IRR { RA, VR }` and `MIRR { RA, VR }` (an array), `XNPV { RR, RX, RX }`, `XIRR { RX, RX, RR }`, `FVSCHEDULE { RR, RX }`, `EFFECT`, `NOMINAL { RR }` (EXTERNAL: references). */
const FINANCIAL: Record<string, string> = {
  PMT: 'sssss', FV: 'sssss', PV: 'sssss', NPER: 'sssss', RATE: 'ssssss', NPV: 'sr+r', IRR: 'as', IPMT: 'ssssss', PPMT: 'ssssss', XNPV: 'rrr', XIRR: 'rrr',
  MIRR: 'ass', SLN: 'sss', SYD: 'ssss', DDB: 'sssss', EFFECT: 'rr', NOMINAL: 'rr', RRI: 'sss', PDURATION: 'sss', ISPMT: 'ssss', FVSCHEDULE: 'rr',
};

/** Reference functions. Source: `ROW { RO }`, `COLUMN { RO }`, `ISREF { RO }`, `ISFORMULA { RO }`, `OFFSET { RO, VR }`, `INDIRECT { VR }`, `CELL { VV, RO }`. */
const REFERENCE: Record<string, string> = {
  ROW: 'r', COLUMN: 'r', OFFSET: 'rssss', INDIRECT: 'ss', ISREF: 'r', ISFORMULA: 'r', CELL: 'sr',
};

/** The functions that make arrays: SEQUENCE, UNIQUE, SORT, SORTBY, FILTER, SPLIT and TRANSPOSE (`{ VO }` in LibreOffice's table, formulabase.cxx:317): see UNVERIFIED (nothing is intersected). */
const ARRAY: Record<string, string> = {
  SEQUENCE: 'aaaa', UNIQUE: 'aaa', SORT: 'aaaa', SORTBY: 'aaa+aa', FILTER: 'aaa', SPLIT: 'aaaa', TRANSPOSE: 'a',
};

export const ARG_CLASS_FAMILIES: ReadonlyArray<readonly [string, Readonly<Record<string, string>>]> = [
  ['math', MATH], ['logical', LOGICAL], ['text', TEXT], ['lookup', LOOKUP], ['stats', STATS], ['date', DATE], ['information', INFORMATION],
  ['financial', FINANCIAL], ['reference', REFERENCE], ['array', ARRAY],
];

/**
 * The argument positions whose class no source settles (see the header): the entry there is `a`, so nothing is intersected, as before S8b.
 * A position is a range `[from, to]` of 0-based argument indexes (`to` of `Infinity`: every argument from there on).
 */
export const UNVERIFIED: ReadonlyMap<string, ReadonlyArray<readonly [number, number]>> = new Map([
  ['AGGREGATE', [[1, Infinity]]],
  ['CONCAT', [[0, Infinity]]],
  ['FILTER', [[0, 0], [2, 2]]],
  ['IFS', [[0, Infinity]]],
  ['MAXIFS', [[0, Infinity]]],
  ['MINIFS', [[0, Infinity]]],
  ['SEQUENCE', [[0, Infinity]]],
  ['SORT', [[0, Infinity]]],
  ['SORTBY', [[0, Infinity]]],
  ['SPLIT', [[0, Infinity]]],
  ['SWITCH', [[0, Infinity]]],
  ['TEXTJOIN', [[0, Infinity]]],
  ['TRANSPOSE', [[0, 0]]],
  ['UNIQUE', [[0, Infinity]]],
  ['XLOOKUP', [[0, 0], [2, Infinity]]],
  ['XMATCH', [[0, 0], [2, Infinity]]],
] as Array<[string, Array<[number, number]>]>);

/** Whether the class of argument `index` of the function is unverified (no source settles it). */
export function isUnverified(name: string, index: number): boolean {
  return (UNVERIFIED.get(name.toUpperCase()) ?? []).some(([from, to]) => index >= from && index <= to);
}

const table = new Map<string, { fixed: string; repeat: string }>();
for (const [, family] of ARG_CLASS_FAMILIES) {
  for (const [name, spec] of Object.entries(family)) {
    const plus = spec.indexOf('+');
    table.set(name, plus < 0 ? { fixed: spec, repeat: '' } : { fixed: spec.slice(0, plus), repeat: spec.slice(plus + 1) });
  }
}

/** Whether the table has an entry for the function (any case). */
export function hasArgClasses(name: string): boolean {
  return table.has(name.toUpperCase());
}

/** The class of argument `index` (0-based) of a call of `name`: an array (nothing intersected) for a function the table does not know and for an argument past what the spec describes. */
export function argClass(name: string, index: number): ArgClass {
  const spec = table.get(name.toUpperCase());
  if (spec === undefined) return 'a';
  if (index < spec.fixed.length) return spec.fixed[index] as ArgClass;
  if (spec.repeat.length === 0) return 'a';
  return spec.repeat[(index - spec.fixed.length) % spec.repeat.length] as ArgClass;
}
