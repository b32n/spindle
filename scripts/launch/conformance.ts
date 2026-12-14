/**
 * The two conformance tables of sheets-core run through the engine for launch-bar rows L5 and L6: the formula table
 * (`formula-conformance-oracle.json`, values LibreOffice recalculated) and the number-format table (`number-format-oracle.json`,
 * what LibreOffice shows, with the rows where Excel is known to differ corrected). The same comparison as the Jest suites make
 * (`formula-conformance-oracle.test.ts`, `number-format/conformance.test.ts`), counted instead of asserted: the rows the engine does
 * not match are the failures those suites list as known.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { formatValue } from '../../packages/sheets-core/src/number-format';
import { WorkbookImpl } from '../../packages/sheets-core/src/workbook';

const CORE = path.resolve(__dirname, '../../packages/sheets-core/src');

export interface FormulaRow {
  function: string;
  formula: string;
  sheet: string | null;
  cell: string;
  cells: Record<string, unknown>;
  group: string;
  expected: unknown;
  spill?: [number, number];
}

export interface FormulaOracle {
  probeData: { cells: Record<string, unknown> };
  rows: FormulaRow[];
}

export interface NumberFormatRow {
  code: string;
  value: number | string;
  expected: string;
  dateSystem?: 1900 | 1904;
}

export interface Conformance {
  formula: { cases: number; matched: number; functions: number; failing: string[] };
  numberFormat: { cases: number; matched: number; codes: number };
}

const colIndex = (label: string): number => [...label].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;

function at(addr: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(addr) as RegExpExecArray;
  return [Number(m[2]) - 1, colIndex(m[1])];
}

/** The engine's result for a row: the value of the formula cell, or the block it spills for an array row. */
function evaluate(oracle: FormulaOracle, row: FormulaRow): unknown {
  const w = new WorkbookImpl('wb', 'WB');
  const sheetId = w.getSheet().id;
  w.renameSheet(sheetId, row.sheet ?? 'Sheet1');
  for (const [ref, v] of Object.entries(row.group === 'probe' ? oracle.probeData.cells : row.cells)) {
    const [r, c] = at(ref);
    if (typeof v === 'string' && v.startsWith('=')) w.setFormula(sheetId, r, c, v);
    else w.setCellValue(sheetId, r, c, v);
  }
  const [r0, c0] = at(row.cell);
  w.setFormula(sheetId, r0, c0, `=${row.formula}`);
  const read = (r: number, c: number): unknown => w.getCellCalculatedValue(sheetId, r, c);
  if (!row.spill) return read(r0, c0);
  const [rows, cols] = row.spill;
  return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => read(r0 + i, c0 + j)));
}

/** An engine error carries trailing detail ("#NAME? Function X not found"): keep the code. */
export function normalise(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(normalise);
  if (v == null) return '';
  if (typeof v === 'string' && v.startsWith('#')) return v.split(' ')[0];
  return v;
}

/** Numbers match to a relative 1e-9, text and booleans exactly, errors by code. */
export function sameValue(actual: unknown, expected: unknown): boolean {
  if (Array.isArray(expected))
    return (
      Array.isArray(actual) &&
      actual.length === expected.length &&
      expected.every((e, i) => sameValue(actual[i], e))
    );
  if (typeof expected === 'number' && typeof actual === 'number') {
    const d = Math.abs(actual - expected);
    return d <= 1e-9 * Math.max(Math.abs(actual), Math.abs(expected)) || d < 1e-12;
  }
  return actual === expected;
}

/** A function's name; the table's rows for the operators are named `(operator)`. */
const FUNCTION_NAME = /^[A-Z][A-Z0-9._]*$/;

/** `functions`: the functions with at least one case the engine matches (an operator row is not a function; one the engine lacks does not count, however many cases name it). */
export function formulaConformance(oracle: FormulaOracle): Conformance['formula'] {
  const failing: string[] = [];
  const matching = new Set<string>();
  for (const row of oracle.rows) {
    let ok: boolean;
    try {
      ok = sameValue(normalise(evaluate(oracle, row)), row.expected);
    } catch {
      ok = false;
    }
    if (!ok) failing.push(row.function);
    else if (FUNCTION_NAME.test(row.function)) matching.add(row.function);
  }
  return {
    cases: oracle.rows.length,
    matched: oracle.rows.length - failing.length,
    functions: matching.size,
    failing,
  };
}

export function numberFormatConformance(rows: NumberFormatRow[]): Conformance['numberFormat'] {
  const matched = rows.filter((r) => {
    try {
      return formatValue(r.value, r.code, { dateSystem: r.dateSystem ?? 1900 }).text === r.expected;
    } catch {
      return false;
    }
  }).length;
  return { cases: rows.length, matched, codes: numberFormatCodes(rows).length };
}

const json = <T>(file: string): T => JSON.parse(readFileSync(path.join(CORE, file), 'utf8')) as T;
const NUMBER_FORMAT_ORACLE = 'number-format/number-format-oracle.json';

/** The distinct codes of the number-format table, in the order they first occur: what the round-trip half of L6 puts through the exporter. */
export function numberFormatCodes(rows: NumberFormatRow[] = json<{ rows: NumberFormatRow[] }>(NUMBER_FORMAT_ORACLE).rows): string[] {
  return [...new Set(rows.map((r) => r.code))];
}

export function readConformance(): Conformance {
  return {
    formula: formulaConformance(json<FormulaOracle>('formula-conformance-oracle.json')),
    numberFormat: numberFormatConformance(json<{ rows: NumberFormatRow[] }>(NUMBER_FORMAT_ORACLE).rows),
  };
}
