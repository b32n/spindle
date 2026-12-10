// The data validation checker (S18): given a cell and what is entered into it, says whether a rule of the sheet allows it, and what a list offers. It reads the workbook and never changes it: nothing is written, marked in the
// graph or emitted. Never throws: whatever a rule, a formula or a value is, an entry is judged or, when the rule cannot be applied, allowed and counted in `status`.
//
// Bounded like the conditional format painter (`cf-eval.ts`): the formulas of a rule (its bounds, its list source, a custom formula) run in the same read-only rule context, in which everything a run may produce is bounded
// (`MAX_CF_RUN_OUTPUT`); the cost of a formula is estimated from its tree before it is run (`cf-cost.ts`) and a formula over `MAX_DV_FORMULA_COST` is not run; an operation (one edit, a paste of many cells) has `MAX_DV_WORK_PER_OP`
// units of work for all its formulas and `MAX_DV_PROBES_PER_OP` looks at the ranges of the rules; what is over a bound is allowed and counted (`status.overBudget`, `status.tooExpensive`), which a host tells. A list is
// read from a range or a name for at most `MAX_DV_LIST_ITEMS` items; a dropdown shows at most `MAX_DV_DROPDOWN_OPTIONS` of them, each at most `MAX_DV_OPTION_CHARS` characters, and says how many there are.
//
// What the editor judges, by type (the entry is what the cell would hold: a number is a number, a date typed in a form the editor reads is its serial, anything else is text; Excel's own behaviour for each is UNVERIFIED, no
// Excel was available): `whole` and `decimal` a number (whole: an integer); `date` a number that is a date serial of the workbook's system; `time` a day fraction (a number from 0 up to 1, or a time typed as `h:mm`, `h:mm:ss`,
// with `AM` or `PM`); `textLength` the number of characters of the entry; `list` one of the items (a list typed in is compared exactly after trimming, a list read from cells without regard to case, a number by value);
// `custom` the formula, run with the entry in the cell, is true (an error is false); `none` anything. The bounds are the numbers of the formulas (`between` and `notBetween` include their ends). A bound that is not a
// number, an error, a formula the engine cannot calculate, makes the rule not applicable: the entry is allowed. An empty entry (clearing a cell) is always allowed, and so is a formula typed in (`=...`): neither is judged.
// A rule whose `showErrorMessage` is off allows the entry (the file's meaning of the flag).

import type { SpreadsheetDvOperator } from '@b32nio/spindle-shared/export/xlsx';
import { CF_FORMULA_BASE_COST, CF_OVERSIZED_RANGE_CELLS, MAX_CF_FORMULA_COST, costOf, shapeOf, type SheetSize } from './cf-cost';
import { CF_ERROR_VALUES, type CfRunner } from './cf-eval';
import type { CfFormula } from './conditional-format';
import { isCompareType, isTwoBounds, type DvRule, type ResolvedDvRule } from './data-validation';
import { MAX_SERIAL } from './formula-parser/functions/date';
import type { StableFormulaNode } from './formula-parser/stable-ast';
import type { DateSystem } from './number-format/dates';
import type { Sheet } from './types';
import { parseDateString } from './utils/format-utils';

// ---- the bounds ------------------------------------------------------------------------------------------------------------------------------

/** The most units of work (`cf-cost.ts`) one run of a formula of a rule may cost; a formula that costs more is not run. Past the 5,000 a conditional format rule has: a rule is run once for an entry, not for every cell of a frame. */
export const MAX_DV_FORMULA_COST = 40 * MAX_CF_FORMULA_COST;
/** The units of work all the formulas of one operation (an edit, a paste) may cost together. */
export const MAX_DV_WORK_PER_OP = 4_000_000;
/** The looks at the ranges of rules one operation may make (a rule's range tested for a cell is one). */
export const MAX_DV_PROBES_PER_OP = 5_000_000;
/** The most items a list read from cells has (32,767 is the limit of a list as understood in Excel, UNVERIFIED; the editor reads 32,768). */
export const MAX_DV_LIST_ITEMS = 32_768;
/** The most options a dropdown shows, and the longest text of one (the rest is left out and counted). */
export const MAX_DV_DROPDOWN_OPTIONS = 1000;
export const MAX_DV_OPTION_CHARS = 255;

// ---- what a check is given and gives ---------------------------------------------------------------------------------------------------------

/** What a checker needs of its workbook. */
export interface DvHost {
  sheet: Sheet;
  /** The runner of the formulas of the sheet's rules in the read-only rule context: `runWith` runs one for the cell (`row`, `col`) as if it held `value`. */
  runner(): DvRunner;
  dateSystem(): DateSystem;
}

/** A runner of formulas that can read one cell as another value than it holds (the entry being judged). */
export interface DvRunner extends CfRunner {
  runWith(compiled: unknown, row: number, col: number, value: unknown): unknown;
}

/** Why an entry was allowed without being judged by a rule that covers its cell. */
export type DvNote = 'blank' | 'formula' | 'silent' | 'notApplied' | 'unevaluable' | 'tooExpensive' | 'overBudget' | 'error';

export type DvVerdict =
  | { ok: true; /** The rule that covers the cell, when one does. */ rule?: DvRule; note?: DvNote }
  | { ok: false; rule: DvRule; style: 'stop' | 'warning' | 'information'; title: string; message: string };

/** What a checker did not judge, for a host to tell. */
export interface DvStatus {
  /** Formulas not run because one run is estimated to cost more than `MAX_DV_FORMULA_COST`. */
  tooExpensive: number;
  /** Cells not judged because the operation was over `MAX_DV_WORK_PER_OP` or `MAX_DV_PROBES_PER_OP`. */
  overBudget: number;
  /** Rules that could not be applied (a bound that is not a number, a formula that is an error). */
  unevaluable: number;
  /** Checks that failed unexpectedly (never thrown). */
  errors: number;
}

/** The items a list offers. */
export interface DvOptions {
  /** The first `MAX_DV_DROPDOWN_OPTIONS` items, each cut at `MAX_DV_OPTION_CHARS` characters. */
  options: string[];
  /** All the items there are (up to `MAX_DV_LIST_ITEMS`). */
  total: number;
  /** The list has more items than the checker reads, or more than the dropdown shows. */
  truncated: boolean;
  /** The list has more items than the checker reads (`MAX_DV_LIST_ITEMS`): `total` is then what it read, not what the source has. */
  over: boolean;
}

/** The message a cell's rule shows when it is selected. */
export interface DvPrompt {
  title?: string;
  message?: string;
}

/** The bounds of a checker (the constants above are their defaults; a test that has no room for a big sheet gives smaller ones, a host has no reason to). */
export interface DvLimits {
  formulaCost: number;
  work: number;
  probes: number;
  listItems: number;
  options: number;
}

export const DV_DEFAULT_TITLE = 'Invalid entry';
export const DV_DEFAULT_MESSAGE = 'This value does not match the data validation rule for this cell.';

// ---- the entry -------------------------------------------------------------------------------------------------------------------------------

/** What is entered: its text and what the cell would hold (a number, a date serial, or the text). */
export interface DvEntry {
  text: string;
  value: number | string | null;
}

/** An entry as the editor stores a typed one: blank is nothing, a number is a number, a date in one of the forms the editor reads is its serial, a time in one of the forms `parseTimeText` reads is its day fraction, anything else is text. */
export function entryOf(raw: string, system: DateSystem): DvEntry {
  if (raw === '') return { text: raw, value: null };
  const number = Number(raw);
  if (raw.trim() !== '' && Number.isFinite(number)) return { text: raw, value: number };
  const serial = parseDateString(raw, system) ?? parseTimeText(raw);
  return { text: raw, value: serial ?? raw };
}

/** A time typed into a cell as the editor stores it: its day fraction and a display pattern in the style typed (`h:mm AM/PM` for a meridiem, `HH:mm:ss` when seconds are typed, else `HH:mm`); `null` for anything else. */
export function timeEntryOf(raw: string): { serial: number; timeFormat: string } | null {
  const serial = parseTimeText(raw);
  if (serial === undefined) return null;
  const timeFormat = /[AaPp][Mm]\s*$/.test(raw) ? 'h:mm AM/PM' : /^\s*\d{1,2}:\d{1,2}:/.test(raw) ? 'HH:mm:ss' : 'HH:mm';
  return { serial, timeFormat };
}

/** A time typed as `h:mm`, `h:mm:ss`, optionally with `AM` or `PM`, as a fraction of a day; `undefined` for anything else. */
export function parseTimeText(text: string): number | undefined {
  const m = /^\s*(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*([AaPp][Mm])?\s*$/.exec(text);
  if (m === null) return undefined;
  let hour = Number(m[1]);
  const [minute, second] = [Number(m[2]), m[3] === undefined ? 0 : Number(m[3])];
  const meridiem = m[4]?.toUpperCase();
  if (minute > 59 || second > 59 || (meridiem === undefined ? hour > 23 : hour < 1 || hour > 12)) return undefined;
  if (meridiem === 'PM' && hour < 12) hour += 12;
  if (meridiem === 'AM' && hour === 12) hour = 0;
  return (hour * 3600 + minute * 60 + second) / 86_400;
}

const isError = (v: unknown): boolean => typeof v === 'string' && CF_ERROR_VALUES.has(v);

/** The first value of what a formula gave (a range gives its first cell). */
function scalar(v: unknown): unknown {
  let one = v;
  for (let i = 0; i < 2 && Array.isArray(one); i++) one = one[0];
  return one;
}

/** A number for a bound: a finite number, or text that is one or a date; `undefined` for anything else (an error, a boolean, a blank). */
function boundOf(v: unknown, system: DateSystem): number | undefined {
  const one = scalar(v);
  if (typeof one === 'number') return Number.isFinite(one) ? one : undefined;
  if (typeof one !== 'string' || isError(one) || one.trim() === '') return undefined;
  const n = Number(one);
  if (Number.isFinite(n)) return n;
  return parseDateString(one, system) ?? parseTimeText(one);
}

function truthy(v: unknown): boolean {
  const one = scalar(v);
  if (typeof one === 'boolean') return one;
  return typeof one === 'number' && one !== 0 && !Number.isNaN(one);
}

function compares(operator: SpreadsheetDvOperator, n: number, a: number, b: number): boolean {
  switch (operator) {
    case 'between':
      return n >= a && n <= b;
    case 'notBetween':
      return n < a || n > b;
    case 'equal':
      return n === a;
    case 'notEqual':
      return n !== a;
    case 'lessThan':
      return n < a;
    case 'lessThanOrEqual':
      return n <= a;
    case 'greaterThan':
      return n > a;
    default:
      return n >= a;
  }
}

// ---- the checker -----------------------------------------------------------------------------------------------------------------------------

interface Compiled {
  node: unknown;
  cost: number;
  /** The tree has a reference relative to the cell: its value differs from cell to cell (so a result is kept for a cell, not for the rule). */
  relative: boolean;
}

/** A list read from its source: the items, and what an entry is compared with. */
interface List {
  items: string[];
  total: number;
  over: boolean;
  /** Typed in: compared exactly (after trimming). */
  typed: boolean;
  texts: Set<string>;
  numbers: Set<number>;
}

/** The values of what a formula gave in reading order (a range is rows of values), at most `MAX_DV_LIST_ITEMS` and one more (so that a list over the bound is told). */
function flatten(v: unknown, into: unknown[], max: number): void {
  if (!Array.isArray(v)) {
    into.push(v);
    return;
  }
  for (const x of v) {
    if (into.length > max) return;
    flatten(x, into, max);
  }
}

const hasRelative = (n: StableFormulaNode): boolean => {
  // (a tree is looked at only after the cost model has accepted it, and it gives a tree deeper than 256 levels an infinite cost)
  const refs = [n.cellRef, n.rangeRef?.start, n.rangeRef?.end];
  if (refs.some((r) => r !== undefined && (r.rowAbsolute !== true || r.colAbsolute !== true))) return true;
  return [...(n.args ?? []), n.left, n.right].some((c) => c !== undefined && hasRelative(c));
};

export interface DvChecker {
  /** Begin an operation: its budgets are filled again and the results kept for the last are dropped (the cells may have changed). Call it before an edit, and before a paste's first cell. */
  begin(): void;
  /** The rule that covers the cell (the first by id when two do), or `undefined`. */
  ruleAt(row: number, col: number): DvRule | undefined;
  /** Judge what is entered (`raw`: the text, as typed or pasted) into a cell. */
  check(row: number, col: number, raw: string): DvVerdict;
  /** The items the list rule of a cell offers, or `undefined` when the cell has no list rule that shows a dropdown. */
  options(row: number, col: number): DvOptions | undefined;
  /** The message to show when the cell is selected, or `undefined`. */
  prompt(row: number, col: number): DvPrompt | undefined;
  readonly status: DvStatus;
}

/** What an evaluation gives when the formula could not be run. */
const NO_VALUE = Symbol('no value');

/** The checker of the validations of a sheet. */
export function createDvChecker(host: DvHost, limits: Partial<DvLimits> = {}): DvChecker {
  const lim: DvLimits = { formulaCost: MAX_DV_FORMULA_COST, work: MAX_DV_WORK_PER_OP, probes: MAX_DV_PROBES_PER_OP, listItems: MAX_DV_LIST_ITEMS, options: MAX_DV_DROPDOWN_OPTIONS, ...limits };
  const status: DvStatus = { tooExpensive: 0, overBudget: 0, unevaluable: 0, errors: 0 };
  let runner: DvRunner | undefined;
  let work = lim.work;
  let probes = lim.probes;
  let compiled = new Map<CfFormula, Compiled | null>();
  let results = new Map<string, unknown>();
  let lists = new Map<string, List | null>();
  let size: SheetSize | undefined;
  /** Why the last formula that was not run was not (for the note of the entry that needed it). */
  let skipped: 'tooExpensive' | 'overBudget' | undefined;
  let rules: readonly ResolvedDvRule[] = [];
  let rulesKey: string | undefined;

  const refresh = (): readonly ResolvedDvRule[] => {
    const key = host.sheet.getDvVersion();
    if (key !== rulesKey) {
      // (the key is kept only when the rules were read: a sheet that throws is asked again)
      rules = host.sheet.getDataValidations();
      rulesKey = key;
      compiled = new Map();
    }
    return rules;
  };

  const sizeNow = (): SheetSize => {
    if (size !== undefined) return size;
    const sheet = host.sheet;
    const out: SheetSize = { stored: sheet.cells.size, rows: 0, cols: 0 };
    for (const [row, col, cell] of sheet.entries()) {
      if (cell.value == null && !cell.formula) continue;
      if (row + 1 > out.rows) out.rows = row + 1;
      if (col + 1 > out.cols) out.cols = col + 1;
    }
    return (size = out);
  };

  /** The tree of a formula made ready for the rule's anchor, with what a run of it costs; `null` when it cannot be run (no tree, a reference to a deleted line, too expensive). */
  const prepare = (found: ResolvedDvRule, formula: CfFormula): Compiled | null => {
    const known = compiled.get(formula);
    if (known !== undefined) return known;
    let out: Compiled | null = null;
    if (formula.ast !== undefined) {
      runner ??= host.runner();
      const node = runner.compile(formula.ast, found.anchor.row, found.anchor.col);
      if (node !== undefined) {
        const box = found.ranges[0];
        const shape = shapeOf(node, { row: box.startRow, col: box.startCol }, { row: box.endRow, col: box.endCol });
        const needsExtent = shape.unbounded > 0 || shape.ranges.some((r) => r.whole || r.area > CF_OVERSIZED_RANGE_CELLS);
        const cost = costOf(shape, needsExtent ? sizeNow() : { stored: host.sheet.cells.size, rows: 0, cols: 0 });
        if (cost > lim.formulaCost) {
          status.tooExpensive++;
          skipped = 'tooExpensive';
        }
        else out = { node, cost: Math.max(cost, CF_FORMULA_BASE_COST), relative: hasRelative(formula.ast) };
      }
    }
    compiled.set(formula, out);
    return out;
  };

  /** The value of a formula of a rule for a cell (the entry `entry` standing in the cell when it is given), or `NO_VALUE` when it cannot be had (not run: why is counted). Results of a formula that does not depend on the entry are kept for the operation. */
  const evaluate = (found: ResolvedDvRule, formula: CfFormula, row: number, col: number, entry?: number | string): unknown => {
    const c = prepare(found, formula);
    if (c === null) return NO_VALUE;
    const key = entry !== undefined ? undefined : `${found.rule.id}|${formula === found.rule.formula1 ? 1 : 2}|${c.relative ? `${row},${col}` : ''}`;
    if (key !== undefined && results.has(key)) return results.get(key);
    if (c.cost > work) {
      status.overBudget++;
      skipped = 'overBudget';
      return NO_VALUE;
    }
    work -= c.cost;
    const r = runner as DvRunner;
    const value = entry === undefined ? r.run(c.node, row, col) : r.runWith(c.node, row, col, entry);
    // (a run that asked for more room than a run has failed as #NUM!: the rule is too big to run)
    if (r.overRoom()) {
      status.tooExpensive++;
      skipped = 'tooExpensive';
      // (a formula that asked for more room than a run has is too big to run, whatever the cell: it is not run again until the rules change)
      compiled.set(formula, null);
      return NO_VALUE;
    }
    if (key !== undefined) results.set(key, value);
    return value;
  };

  /** The rule that covers the cell: the first of the rules, which are in the order of their ids; `NO_VALUE` when the operation has no looks left. */
  const find = (row: number, col: number): ResolvedDvRule | undefined | typeof NO_VALUE => {
    for (const found of refresh()) {
      for (const r of found.ranges) {
        if (--probes < 0) {
          status.overBudget++;
          return NO_VALUE;
        }
        if (row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol) return found;
      }
    }
    return undefined;
  };

  const readList = (found: ResolvedDvRule, row: number, col: number): List | null => {
    const { rule } = found;
    const relative = rule.formula1 !== undefined && prepare(found, rule.formula1)?.relative === true;
    const key = `${rule.id}|${relative ? `${row},${col}` : ''}`;
    const kept = lists.get(key);
    if (kept !== undefined) return kept;
    const list: List = { items: [], total: 0, over: false, typed: rule.items !== undefined, texts: new Set(), numbers: new Set() };
    let values: unknown[] = rule.items ?? [];
    if (rule.items === undefined) {
      const got = rule.formula1 === undefined ? NO_VALUE : evaluate(found, rule.formula1, row, col);
      // (a range gives rows of cells, a single value gives itself; an error is no list)
      values = [];
      if (got !== NO_VALUE) flatten(got, values, lim.listItems);
      if (got === NO_VALUE || (values.length === 1 && isError(values[0]))) {
        lists.set(key, null);
        return null;
      }
    }
    for (const v of values) {
      if (v === null || v === undefined || v === '') continue;
      const text = typeof v === 'string' ? v : typeof v === 'number' || typeof v === 'boolean' ? String(v) : undefined;
      if (text === undefined) continue;
      if (list.total >= lim.listItems) {
        list.over = true;
        break;
      }
      list.total++;
      if (list.items.length < lim.options) list.items.push(text.length > MAX_DV_OPTION_CHARS ? text.slice(0, MAX_DV_OPTION_CHARS) : text);
      if (list.typed) list.texts.add(text.trim());
      else {
        list.texts.add(text.toLowerCase());
        if (typeof v === 'number' && Number.isFinite(v)) list.numbers.add(v);
      }
    }
    lists.set(key, list);
    return list;
  };

  const inList = (list: List, entry: DvEntry): boolean => {
    if (list.typed) return list.texts.has(entry.text.trim());
    if (typeof entry.value === 'number' && list.numbers.has(entry.value)) return true;
    return list.texts.has(entry.text.toLowerCase());
  };

  /** Whether the entry is allowed by the rule: `true`, `false`, or a note for a rule that cannot be applied. */
  const judge = (found: ResolvedDvRule, entry: DvEntry, row: number, col: number): boolean | DvNote => {
    const { rule } = found;
    const system = host.dateSystem();
    switch (rule.type) {
      case 'none':
        return true;
      case 'list': {
        const list = readList(found, row, col);
        return list === null ? 'unevaluable' : inList(list, entry);
      }
      case 'custom': {
        if (rule.formula1 === undefined) return 'notApplied';
        // (a blank entry was allowed before a rule was asked: the entry has a value here)
        const got = evaluate(found, rule.formula1, row, col, entry.value as number | string);
        return got === NO_VALUE ? 'unevaluable' : truthy(got);
      }
      default: {
        if (!isCompareType(rule.type) || rule.operator === undefined || rule.formula1 === undefined) return 'notApplied';
        const first = evaluate(found, rule.formula1, row, col);
        const second = isTwoBounds(rule.operator) && rule.formula2 !== undefined ? evaluate(found, rule.formula2, row, col) : undefined;
        if (first === NO_VALUE || second === NO_VALUE) return 'unevaluable';
        const a = boundOf(first, system);
        const b = second === undefined ? a : boundOf(second, system);
        if (a === undefined || b === undefined) return 'unevaluable';
        // (what is compared: the entry's number, or its length)
        let n: number | undefined;
        if (rule.type === 'textLength') n = typeof entry.value === 'number' ? String(entry.value).length : entry.text.length;
        else n = typeof entry.value === 'number' ? entry.value : undefined;
        if (n === undefined || !Number.isFinite(n)) return false;
        if (rule.type === 'whole' && !Number.isInteger(n)) return false;
        if (rule.type === 'date' && !(n >= 0 && n <= MAX_SERIAL[system])) return false;
        if (rule.type === 'time' && !(n >= 0 && n < 1)) return false;
        return compares(rule.operator, n, a, b);
      }
    }
  };

  return {
    begin() {
      work = lim.work;
      probes = lim.probes;
      results = new Map();
      lists = new Map();
      size = undefined;
      runner = undefined;
      compiled = new Map();
    },

    ruleAt(row, col) {
      try {
        const found = find(row, col);
        return found === NO_VALUE ? undefined : found?.rule;
      } catch {
        status.errors++;
        return undefined;
      }
    },

    check(row, col, raw) {
      try {
        const found = find(row, col);
        if (found === NO_VALUE) return { ok: true, note: 'overBudget' };
        if (found === undefined) return { ok: true };
        const { rule } = found;
        if (raw === '') return { ok: true, rule, note: 'blank' };
        if (raw.startsWith('=')) return { ok: true, rule, note: 'formula' };
        skipped = undefined;
        const verdict = judge(found, entryOf(raw, host.dateSystem()), row, col);
        if (verdict === true) return { ok: true, rule };
        if (typeof verdict === 'string') {
          // (a rule that could not be applied: a formula that was not run says why, any other counts as a rule that is not applicable)
          if (verdict === 'unevaluable' && skipped === undefined) status.unevaluable++;
          return { ok: true, rule, note: verdict === 'unevaluable' ? skipped ?? verdict : verdict };
        }
        if (rule.showErrorMessage !== true) return { ok: true, rule, note: 'silent' };
        return { ok: false, rule, style: rule.errorStyle ?? 'stop', title: rule.errorTitle ?? DV_DEFAULT_TITLE, message: rule.error ?? DV_DEFAULT_MESSAGE };
      } catch {
        status.errors++;
        return { ok: true, note: 'error' };
      }
    },

    options(row, col) {
      try {
        const found = find(row, col);
        if (found === NO_VALUE || found === undefined || found.rule.type !== 'list' || found.rule.hideDropDown === true) return undefined;
        skipped = undefined;
        const list = readList(found, row, col);
        if (list === null && skipped === undefined) status.unevaluable++;
        return list === null ? undefined : { options: list.items, total: list.total, truncated: list.over || list.total > list.items.length, over: list.over };
      } catch {
        status.errors++;
        return undefined;
      }
    },

    prompt(row, col) {
      try {
        if (host.sheet.getDvSettings()?.disablePrompts === true) return undefined;
        const found = find(row, col);
        if (found === NO_VALUE || found === undefined || found.rule.showInputMessage !== true) return undefined;
        const { promptTitle: title, prompt: message } = found.rule;
        return title === undefined && message === undefined ? undefined : { ...(title === undefined ? {} : { title }), ...(message === undefined ? {} : { message }) };
      } catch {
        status.errors++;
        return undefined;
      }
    },

    status,
  };
}
