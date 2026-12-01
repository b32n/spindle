// How each built-in function takes its arguments, for Excel's implicit intersection in a legacy formula (one the file saved without the array
// mark): what Excel does with a range, or an expression over ranges, in an argument depends on the parameter.
//
// Four classes (Excel's own "value", "reference" and "array" parameter classes, written `s`, `r` and `a`, plus `p`):
//   s  a value: a range given here is intersected with the formula's row or column (`LEN(A1:A3)` in F2 is LEN(A2), in F5 `#VALUE!`), and so is
//      every range operand of an operator or call inside it (`IF(A1:A3>1,1,0)`)
//   r  a reference (or list of references) the function reads whole: a bare range passes as it is (`SUM(A1:A3)`), but an expression over a range is
//      worked out in a value context, so each range operand in it is intersected (`SUM(A1:A3*2)` in F2 is SUM(A2*2): the classic function
//      that needs Ctrl+Shift+Enter)
//   a  an array: the whole argument, and everything inside it, is worked out as an array (`SUMPRODUCT(A1:A3*2)`, `INDEX(A1:A3*2,2)`, `LOOKUP(2,1/(A1:A3<>""),B1:B3)`)
//   p  the argument is passed through as the result of the call: it has the class of the call's own place. Only functions that return a reference have it
//      (`IF`'s branches, `CHOOSE`'s values: `SUM(CHOOSE(1,A1:A3,B1:B3))` sums the range without Ctrl+Shift+Enter); IFERROR and IFNA return a value (`s` for both)
//
// A spec is the classes of the leading arguments, then `+` and the classes of the group that repeats for the rest (`sr+r`: a value and a reference, then more
// references; `rrs+rs` is SUMIFS: a range, a criteria range and criterion, then pairs). An argument the spec does not reach is an array (nothing is intersected).
//
// SOURCES, by family (the function catalog's arguments carry names only). Microsoft's function reference pages (support.microsoft.com, "<name>
// function") say for each argument whether it is a number, text, logical value ("value"), a reference or range, or an array; "Guidelines and examples
// of array formulas" and "Implicit intersection operator: @" say which expressions need Ctrl+Shift+Enter in a legacy formula and that an old formula
// that returns a range where one value is needed is read with `@`. The class of a parameter is that documented type, and the long-known
// CSE-or-not behaviour of the classic functions settles `r` from `a` (SUM(IF(..)), LARGE(IF(..)), MATCH(1,(..)*(..),0) need CSE: reference
// parameters; SUMPRODUCT, INDEX(..,0), LOOKUP(2,1/(..),..), FREQUENCY, MMULT, CORREL, SLOPE do not: array parameters). As a cross-check only, the parameter classes of
// LibreOffice's OOXML import (sc/source/filter/oox/formulabase.cxx, which follow Excel's token classes) were read for the classic functions
// of every family below; they agree with the table wherever they were read (a summary of that file was read, not the whole table: that is a
// cross-check and not a proof).
//
// WHERE EXCEL'S DOCUMENTATION DOES NOT SETTLE A PARAMETER the entry is `a` (nothing is intersected: the safe side, because a missing `@` leaves the
// engine's array result as before, while a wrong `@` would turn a right value into a wrong one), and the function is listed in `UNSETTLED`:
//   - the functions Excel added with dynamic arrays and after (XLOOKUP, XMATCH, FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, TEXTJOIN, CONCAT, IFS, SWITCH,
//     MAXIFS, MINIFS): the pages do not say how a legacy formula reads a range there;
//   - AGGREGATE (the array form takes expressions without Ctrl+Shift+Enter but the page does not give it per argument), N and T (a reference or a value),
//     TRANSPOSE (the argument is an array; the page documents the result), SPLIT (not an Excel function: the file's result is `#NAME?`).

export type ArgClass = 's' | 'r' | 'a' | 'p';

/** Math, trig and rounding: every argument is a number (a value); the aggregates read references; SUMPRODUCT and the SUMX* family read arrays. */
const MATH: Record<string, string> = {
  SUM: 'r+r', AVERAGE: 'r+r', COUNT: 'r+r', COUNTA: 'r+r', MAX: 'r+r', MIN: 'r+r', PRODUCT: 'r+r', SUMSQ: 'r+r', GCD: 'r+r', LCM: 'r+r',
  COUNTBLANK: 'r', SUMPRODUCT: 'a+a', SUMX2MY2: 'aa', SUMX2PY2: 'aa', SUMXMY2: 'aa',
  SUMIF: 'rsr', SUMIFS: 'rrs+rs', COUNTIF: 'rs', COUNTIFS: 'rs+rs', AVERAGEIF: 'rsr', AVERAGEIFS: 'rrs+rs',
  SUBTOTAL: 'sr+r', AGGREGATE: 'ssa+a',
  MAXIFS: 'aaa+aa', MINIFS: 'aaa+aa',
  ABS: 's', SIGN: 's', INT: 's', TRUNC: 'ss', ROUND: 'ss', ROUNDUP: 'ss', ROUNDDOWN: 'ss', MROUND: 'ss', CEILING: 'ss', FLOOR: 'ss', MOD: 'ss',
  POWER: 'ss', SQRT: 's', EXP: 's', LN: 's', LOG: 'ss', LOG10: 's', RAND: '', RANDBETWEEN: 'ss', SIN: 's', COS: 's', TAN: 's', ASIN: 's', ACOS: 's',
  ATAN: 's', ATAN2: 'ss', SINH: 's', COSH: 's', TANH: 's', ASINH: 's', ACOSH: 's', ATANH: 's', PI: '', RADIANS: 's', DEGREES: 's', FACT: 's',
  FACTDOUBLE: 's', COMBIN: 'ss', PERMUT: 'ss', EVEN: 's', ODD: 's', ISEVEN: 's', ISODD: 's', 'CEILING.MATH': 'sss', 'FLOOR.MATH': 'sss',
  SQRTPI: 's', QUOTIENT: 'ss',
};

/** Logical: AND, OR and XOR read references; the tests are values; the branches of IF pass through (IF returns a reference: `SUM(IF(c,A1:A3,B1:B3))` is a classic non-array formula); IFERROR and IFNA return a value, so both of their arguments are values. */
const LOGICAL: Record<string, string> = {
  AND: 'r+r', OR: 'r+r', XOR: 'r+r', NOT: 's', TRUE: '', FALSE: '', IF: 'spp', IFERROR: 'ss', IFNA: 'ss', IFS: 'aa+aa', SWITCH: 'aaa+aa',
};

/** Text: every argument is text or a number (a value), except CONCAT and TEXTJOIN, which take ranges (their pages say so, and Excel's docs do not settle how a legacy formula reads them). */
const TEXT: Record<string, string> = {
  CONCAT: 'a+a', CONCATENATE: 's+s', TEXTJOIN: 'aaa+a', LEFT: 'ss', RIGHT: 'ss', MID: 'sss', LEN: 's', FIND: 'sss', SEARCH: 'sss', SUBSTITUTE: 'ssss',
  REPLACE: 'ssss', UPPER: 's', LOWER: 's', PROPER: 's', TRIM: 's', TEXT: 'ss', VALUE: 's', REPT: 'ss', CHAR: 's', CODE: 's', EXACT: 'ss', CLEAN: 's',
  NUMBERVALUE: 'sss', UNICHAR: 's', UNICODE: 's', FIXED: 'sss', DOLLAR: 'ss', BASE: 'sss', DECIMAL: 'ss', ROMAN: 'ss', ARABIC: 's',
  T: 'a',
};

/** Lookup: the value looked up is a value, the table and the vectors are references or arrays (the page's "array" arguments), the indexes are values. */
const LOOKUP: Record<string, string> = {
  VLOOKUP: 'srss', HLOOKUP: 'srss', MATCH: 'srs', LOOKUP: 'saa', INDEX: 'ass', CHOOSE: 'sp+p', ROWS: 'r', COLUMNS: 'r', ADDRESS: 'sssss', HYPERLINK: 'ss',
  XLOOKUP: 'aaaaaa', XMATCH: 'aaaa',
};

/** Statistics: the data are references (lists) or arrays (the paired functions), the other arguments values. */
const STATS: Record<string, string> = {
  MEDIAN: 'r+r', MODE: 'r+r', 'MODE.SNGL': 'r+r', VAR: 'r+r', VARP: 'r+r', 'VAR.S': 'r+r', 'VAR.P': 'r+r', STDEV: 'r+r', STDEVP: 'r+r', 'STDEV.S': 'r+r',
  'STDEV.P': 'r+r', GEOMEAN: 'r+r',
  PERCENTILE: 'rs', 'PERCENTILE.INC': 'rs', 'PERCENTILE.EXC': 'rs', QUARTILE: 'rs', 'QUARTILE.INC': 'rs', 'QUARTILE.EXC': 'rs', LARGE: 'rs', SMALL: 'rs',
  RANK: 'srs', 'RANK.EQ': 'srs',
  CORREL: 'aa', COVAR: 'aa', SLOPE: 'aa', INTERCEPT: 'aa', RSQ: 'aa', FORECAST: 'saa', 'FORECAST.LINEAR': 'saa', FREQUENCY: 'aa',
};

/** Date and time: values; the holidays of the working-day functions are a list of references. */
const DATE: Record<string, string> = {
  TODAY: '', NOW: '', DATE: 'sss', TIME: 'sss', YEAR: 's', MONTH: 's', DAY: 's', HOUR: 's', MINUTE: 's', SECOND: 's', WEEKDAY: 'ss', WEEKNUM: 'ss',
  EDATE: 'ss', EOMONTH: 'ss', DATEDIF: 'sss', NETWORKDAYS: 'ssr', WORKDAY: 'ssr', DATEVALUE: 's', TIMEVALUE: 's', DAYS: 'ss', DAYS360: 'sss',
  YEARFRAC: 'sss', ISOWEEKNUM: 's', 'WORKDAY.INTL': 'sssr', 'NETWORKDAYS.INTL': 'sssr',
};

/** Information: the IS functions take a value (`ISBLANK(A1:A3)` in a legacy formula is ISBLANK of one cell); N and T are unsettled. */
const INFORMATION: Record<string, string> = {
  ISBLANK: 's', ISNUMBER: 's', ISTEXT: 's', ISLOGICAL: 's', ISERROR: 's', ISERR: 's', ISNA: 's', TYPE: 's', 'ERROR.TYPE': 's', NA: '', N: 'a', ISNONTEXT: 's',
};

/** Financial: values, except the cash-flow lists (references). */
const FINANCIAL: Record<string, string> = {
  PMT: 'sssss', FV: 'sssss', PV: 'sssss', NPER: 'sssss', RATE: 'ssssss', NPV: 'sr+r', IRR: 'rs', IPMT: 'ssssss', PPMT: 'ssssss', XNPV: 'srr', XIRR: 'rrs',
  MIRR: 'rss', SLN: 'sss', SYD: 'ssss', DDB: 'sssss', EFFECT: 'ss', NOMINAL: 'ss', RRI: 'sss', PDURATION: 'sss', ISPMT: 'ssss', FVSCHEDULE: 'sr',
};

/** Reference functions: they read the reference they are given; INDIRECT and the offsets are values. */
const REFERENCE: Record<string, string> = {
  ROW: 'r', COLUMN: 'r', OFFSET: 'rssss', INDIRECT: 'ss', ISREF: 'r', ISFORMULA: 'r', CELL: 'sr',
};

/** The functions that make arrays (dynamic-array era): unsettled, nothing is intersected. */
const ARRAY: Record<string, string> = {
  SEQUENCE: 'aaaa', UNIQUE: 'aaa', SORT: 'aaaa', SORTBY: 'aaa+aa', FILTER: 'aaa', SPLIT: 'aaaa', TRANSPOSE: 'a',
};

export const ARG_CLASS_FAMILIES: ReadonlyArray<readonly [string, Readonly<Record<string, string>>]> = [
  ['math', MATH], ['logical', LOGICAL], ['text', TEXT], ['lookup', LOOKUP], ['stats', STATS], ['date', DATE], ['information', INFORMATION],
  ['financial', FINANCIAL], ['reference', REFERENCE], ['array', ARRAY],
];

/** The functions whose entry is `a` because Excel's documentation does not settle the class (see the header). */
export const UNSETTLED: ReadonlySet<string> = new Set([
  'XLOOKUP', 'XMATCH', 'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'TEXTJOIN', 'CONCAT', 'IFS', 'SWITCH', 'MAXIFS', 'MINIFS', 'AGGREGATE', 'N', 'T',
  'TRANSPOSE', 'SPLIT',
]);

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
