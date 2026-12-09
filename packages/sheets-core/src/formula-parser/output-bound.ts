// The size of what a formula makes, bounded before it is made (S17). A conditional format rule is run by the painter for every cell shown, so the
// evaluator asks `EvaluationContext.reserveOutput` for the room of a text or an array a function call or an operator is about to make: the room is a
// budget of a run, and a call that asks for more than is left throws `#NUM!` before it allocates. This is the one place that knows how large a result
// will be, whichever function makes it; a cell's own formula has no `reserveOutput` and none of this runs for it.
//
// What is charged is the GROWTH of a result: the units (characters of a text, elements of an array) it holds beyond the largest of its arguments, as a
// result no larger than an argument allocates no more than the argument did, and every value a run makes is charged when it is made, so a chain
// (SUBSTITUTE(SUBSTITUTE(...))) pays at each link and its arguments never grow past the budget.

import { toNum, toText } from './functions/helpers';

/** The units a value holds: the characters of a text, the sum over the elements of an array, 1 for anything else. */
export function unitsOf(value: unknown): number {
  if (typeof value === 'string') return value.length;
  if (Array.isArray(value)) {
    let total = 0;
    // (an error value, which an element-wise function gives for an element it cannot read, is one unit as a number is)
    for (const row of value as unknown[]) total += typeof row === 'string' && row.charCodeAt(0) === 35 && row.length <= 8 ? 1 : unitsOf(row);
    return total;
  }
  return 1;
}

/** The rows and columns of the matrix an element-wise function makes of its arguments: the largest of each over the arrays among them (1 x 1 when none is an array). */
function gridOf(args: unknown[]): { rows: number; cols: number } {
  let rows = 1;
  let cols = 1;
  for (const a of args) {
    if (!Array.isArray(a)) continue;
    // (a flat array is one row, as `toMatrix` reads it)
    const grid = Array.isArray(a[0]) ? (a as unknown[][]) : [a as unknown[]];
    rows = Math.max(rows, grid.length);
    for (const row of grid) cols = Math.max(cols, Array.isArray(row) ? row.length : 1);
  }
  return { rows, cols };
}

/** The numbers among the elements of a value (a text that reads as one too). */
function numbersOf(value: unknown): number[] {
  const out: number[] = [];
  const walk = (v: unknown): void => {
    if (Array.isArray(v)) for (const x of v) walk(x);
    else if (typeof v === 'number' && Number.isFinite(v)) out.push(v);
    else if (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v))) out.push(Number(v));
  };
  walk(value);
  return out;
}

/** The characters of a number written by FIXED or DOLLAR to `decimals` places, at most, for the largest of the numbers read. */
function fixedElementLength(numbers: unknown, decimalsArg: unknown): number {
  const largest = numbersOf(numbers).reduce((m, n) => Math.max(m, Math.abs(n)), 0);
  const digits = largest >= 1 ? Math.min(309, Math.floor(Math.log10(largest)) + 1) : 1;
  const decimals = decimalsArg === undefined ? 2 : Math.max(0, Math.min(127, Math.trunc(numbersOf(decimalsArg).reduce((m, n) => Math.max(m, n), 0))));
  return digits + Math.floor(digits / 3) + (decimals > 0 ? decimals + 1 : 0) + 4;
}

export function textUnits(value: unknown): number {
  if (Array.isArray(value)) return (value as unknown[]).reduce<number>((n, v) => n + textUnits(v), 0);
  return typeof value === 'string' ? value.length : toText(value).length;
}

/** How many times `old` is found in `text`, as `split` would cut it (not overlapping), without making the pieces. */
function occurrences(text: string, old: string): number {
  let count = 0;
  for (let at = text.indexOf(old); at >= 0; at = text.indexOf(old, at + old.length)) count++;
  return count;
}

function elementsOf(value: unknown): number {
  return Array.isArray(value) ? (value as unknown[]).reduce<number>((n, row) => n + (Array.isArray(row) ? row.length : 1), 0) : 1;
}

function flatCount(args: unknown[]): number {
  return args.reduce<number>((n, a) => n + elementsOf(a), 0);
}

/**
 * The functions that can make a result larger than their arguments, each with the units its result holds, worked out from the arguments without
 * making it (it may throw what the function itself would throw for an argument, which the guard leaves to the function). Every other function is
 * listed in `CONSTANT_GROWTH_FUNCTIONS`; a test holds that the two lists together are every function registered.
 */
export const OUTPUT_ESTIMATES: Readonly<Record<string, (args: unknown[]) => number>> = {
  // the pieces joined, so the sum of them: only a repeated argument grows past the largest
  CONCAT: (args) => args.reduce<number>((n, a) => n + textUnits(a), 0),
  CONCATENATE: (args) => args.reduce<number>((n, a) => n + textUnits(a), 0),
  // the pieces, and the delimiter between each two
  TEXTJOIN: (args) => {
    const rest = args.slice(2);
    return textUnits(args[0]) * Math.max(0, flatCount(rest) - 1) + rest.reduce<number>((n, a) => n + textUnits(a), 0);
  },
  // every found copy of the old text becomes the new (or the one asked for)
  SUBSTITUTE: (args) => {
    const text = toText(args[0]);
    const old = toText(args[1]);
    const added = toText(args[2]).length;
    if (old === '') return text.length;
    const count = args[3] === undefined ? occurrences(text, old) : 1;
    return text.length + count * (added - old.length);
  },
  REPLACE: (args) => toText(args[0]).length + toText(args[3]).length,
  REPT: (args) => toText(args[0]).length * Math.max(0, Math.floor(toNum(args[1]))),
  // the number's own digits, and the text of an `@` section for every `@` of the code
  TEXT: (args) => {
    const code = toText(args[1]);
    return code.length + 400 + toText(args[0]).length * (code.split('@').length - 1);
  },
  // an element-wise function makes a matrix of the largest rows and columns of its arguments, each element as long as it is written
  FIXED: (args) => {
    const { rows, cols } = gridOf(args);
    return rows * cols * fixedElementLength(args[0], args[1]);
  },
  DOLLAR: (args) => {
    const { rows, cols } = gridOf(args);
    return rows * cols * fixedElementLength(args[0], args[1]);
  },
  BASE: (args) => {
    const { rows, cols } = gridOf(args);
    return rows * cols * Math.max(53, Math.min(255, Math.trunc(numbersOf(args[2]).reduce((m, n) => Math.max(m, n), 0))));
  },
  ROMAN: (args) => {
    const { rows, cols } = gridOf(args);
    return rows * cols * 15;
  },
  SEQUENCE: (args) => Math.trunc(toNum(args[0])) * (args[1] !== undefined ? Math.trunc(toNum(args[1])) : 1),
  // a matrix as wide as its longest row and as high as it is wide
  TRANSPOSE: (args) => {
    const rows = Array.isArray(args[0]) ? (args[0] as unknown[]) : [args[0]];
    let width = 0;
    let height = 0;
    for (const row of rows) {
      height++;
      width = Math.max(width, Array.isArray(row) ? row.length : 1);
    }
    return width * height;
  },
  // as many rows as the ones that are kept: no more than the argument holds, so nothing is added
  UNIQUE: (args) => unitsOf(args[0]),
  SORT: (args) => unitsOf(args[0]),
  SORTBY: (args) => unitsOf(args[0]),
  FILTER: (args) => unitsOf(args[0]) + (args[2] === undefined ? 0 : unitsOf(args[2])),
  SPLIT: (args) => toText(args[0]).length,
  // one row of `bins + 1` counts
  FREQUENCY: (args) => unitsOf(args[1]) + 1,
};

/**
 * The functions whose result is no larger than their arguments, or than a constant (a digit count, a Roman numeral, an address), or is a number,
 * a boolean or a date. UPPER, LOWER and PROPER can make a character into up to three (the German sharp s) once, never again: it is no growth to chain.
 */
export const CONSTANT_GROWTH_FUNCTIONS: ReadonlySet<string> = new Set([
  'SUM AVERAGE COUNT COUNTA COUNTBLANK MAX MIN PRODUCT SUMPRODUCT SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF AVERAGEIFS SUBTOTAL ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR MOD POWER SQRT EXP LN LOG LOG10 GCD LCM RAND RANDBETWEEN SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH ASINH ACOSH ATANH PI RADIANS DEGREES FACT FACTDOUBLE COMBIN PERMUT SUMSQ EVEN ODD ISEVEN ISODD CEILING.MATH FLOOR.MATH QUOTIENT SQRTPI SUMX2MY2 SUMX2PY2 SUMXMY2 MAXIFS MINIFS AGGREGATE AND OR XOR NOT TRUE FALSE',
  'LEFT RIGHT MID LEN FIND SEARCH UPPER LOWER PROPER TRIM VALUE CHAR CODE EXACT CLEAN NUMBERVALUE UNICHAR UNICODE T DECIMAL ARABIC',
  'VLOOKUP HLOOKUP XLOOKUP MATCH XMATCH INDEX LOOKUP CHOOSE ROWS COLUMNS ADDRESS HYPERLINK',
  'MEDIAN MODE VAR VARP STDEV STDEVP PERCENTILE QUARTILE RANK LARGE SMALL CORREL COVAR STDEV.S STDEV.P VAR.S VAR.P PERCENTILE.INC QUARTILE.INC RANK.EQ MODE.SNGL PERCENTILE.EXC QUARTILE.EXC GEOMEAN SLOPE INTERCEPT RSQ FORECAST FORECAST.LINEAR',
  'TODAY NOW DATE TIME YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY WEEKNUM EDATE EOMONTH DATEDIF NETWORKDAYS WORKDAY DATEVALUE TIMEVALUE DAYS DAYS360 YEARFRAC ISOWEEKNUM WORKDAY.INTL NETWORKDAYS.INTL',
  'NA N PMT FV PV NPER NPV IRR RATE IPMT PPMT XNPV XIRR MIRR SLN SYD DDB EFFECT NOMINAL RRI PDURATION ISPMT FVSCHEDULE',
  'IF IFERROR IFNA IFS SWITCH ISBLANK ISNUMBER ISNONTEXT ISTEXT ISLOGICAL ISERROR ISERR ISNA TYPE ERROR.TYPE',
  'ROW COLUMN OFFSET INDIRECT ISREF ISFORMULA CELL',
].flatMap((line) => line.split(' ')));

/**
 * The room a call of the function `name` with the evaluated arguments `args` takes, in units beyond its largest argument; 0 when it makes nothing
 * larger than an argument. A throw of the estimate is the function's own to make.
 */
export function callGrowth(name: string, args: unknown[]): number {
  let largest = 0;
  let elements = 0;
  for (const a of args) {
    largest = Math.max(largest, unitsOf(a));
    elements = Math.max(elements, elementsOf(a));
  }
  // (whichever the function is, one that works element by element over arrays makes a matrix of the largest rows by the largest columns: an outer product of a row and a column)
  const { rows, cols } = gridOf(args);
  let growth = rows * cols > elements ? rows * cols - elements : 0;
  const estimate = OUTPUT_ESTIMATES[name];
  if (estimate === undefined) return growth;
  try {
    const made = estimate(args);
    if (made > largest) growth = Math.max(growth, made - largest);
  } catch {
    // (the function throws it)
  }
  return growth;
}

/** The room `&` takes for two texts: the characters beyond the longer. */
export function joinGrowth(left: unknown, right: unknown): number {
  return Math.min(textUnits(left), textUnits(right));
}

/**
 * The room an element-wise operator takes for the matrix of `rows` x `cols` it makes: the units it holds (for `&` the characters of the texts it
 * joins, `joined`; otherwise one per element) beyond the larger operand: the outer product of a row and a column, or a text meeting a range.
 */
export function broadcastGrowth(made: number, left: unknown, right: unknown): number {
  return Math.max(0, made - Math.max(unitsOf(left), unitsOf(right)));
}

/** The units a result holds when it is a text or an array (0 for a number, a boolean, a date). */
export function resultUnits(value: unknown): number {
  return typeof value === 'string' || Array.isArray(value) ? unitsOf(value) : 0;
}


/**
 * After a call of a function that is not in `OUTPUT_ESTIMATES`: the growth it made anyway (the caller asks the room for it), the last line of defence for a function that was listed as
 * making nothing larger than its arguments and does (the table test is what holds the list true; this one cannot act before the allocation, only keep
 * the next link of a chain from being made).
 */
export function unplannedGrowth(name: string, args: unknown[], result: unknown): number {
  if (name in OUTPUT_ESTIMATES) return 0;
  const made = resultUnits(result);
  let largest = 0;
  for (const a of args) largest = Math.max(largest, unitsOf(a));
  return Math.max(0, made - largest);
}
