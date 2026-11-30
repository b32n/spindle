import { MAX_SHEET_COLS, MAX_SHEET_ROWS } from './formula-parser/types';
import type { CalcSettings, SheetVisibility, SortOrder } from './types';

// Sheet and workbook properties (S7): visibility, tab colour, zoom, right-to-left, the 1904 date system and the calculation settings.
// A value comes from a file, a collaborator or a saved document, so every one passes through these before it is stored, written to
// a file or put in the shared document: anything outside what the file format (ECMA-376) allows is dropped, never coerced to something else.

const VISIBILITIES: ReadonlySet<string> = new Set<SheetVisibility>(['visible', 'hidden', 'veryHidden']);

/** The visibility a value stands for; `undefined` for anything else (a missing value is visible). Never throws. */
export function sanitizeVisibility(value: unknown): SheetVisibility | undefined {
  return typeof value === 'string' && VISIBILITIES.has(value) ? (value as SheetVisibility) : undefined;
}

/** Excel's zoom range, in percent. */
export const MIN_ZOOM = 10;
export const MAX_ZOOM = 400;

/** A zoom in percent as a whole number in Excel's range (10 to 400), or `undefined` for anything else (NaN, a string, out of range). */
export function sanitizeZoom(value: unknown): number | undefined {
  if (typeof value !== 'number' || !Number.isFinite(value)) return undefined;
  const zoom = Math.round(value);
  return zoom >= MIN_ZOOM && zoom <= MAX_ZOOM ? zoom : undefined;
}

const TAB_COLOR = /^#[0-9a-fA-F]{6}$/;

/** A tab colour as `#rrggbb` (lower case), or `undefined` for anything else. */
export function sanitizeTabColor(value: unknown): string | undefined {
  return typeof value === 'string' && TAB_COLOR.test(value) ? value.toLowerCase() : undefined;
}

/** Excel's iteration limits: up to 32767 iterations. */
export const MAX_ITERATE_COUNT = 32767;

/** Whether `v` is an own property of `o` (a file or peer may name `__proto__`, `constructor`...). */
const own = (o: object, k: string): boolean => Object.prototype.hasOwnProperty.call(o, k);

const BOOLEAN_CALC_KEYS = ['iterate', 'fullCalcOnLoad', 'calcOnSave', 'fullPrecision', 'concurrentCalc', 'forceFullCalc'] as const;

/**
 * The calculation settings a value stands for: only the known fields, each in the range the file format allows (`calcMode`
 * `auto|manual|autoNoTable`, `refMode` `A1|R1C1`, `iterateCount` a whole number 1 to 32767, `iterateDelta` a finite number of 0 or more,
 * the rest booleans). `undefined` when nothing is left. The values are only stored and written back: the editor does not apply them.
 */
export function sanitizeCalcSettings(value: unknown): CalcSettings | undefined {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
  const v = value as Record<string, unknown>;
  const out: CalcSettings = {};
  if (own(v, 'calcMode') && (v.calcMode === 'auto' || v.calcMode === 'manual' || v.calcMode === 'autoNoTable')) out.calcMode = v.calcMode;
  if (own(v, 'refMode') && (v.refMode === 'A1' || v.refMode === 'R1C1')) out.refMode = v.refMode;
  for (const key of BOOLEAN_CALC_KEYS) if (own(v, key) && typeof v[key] === 'boolean') out[key] = v[key] as boolean;
  if (own(v, 'iterateCount') && typeof v.iterateCount === 'number' && Number.isInteger(v.iterateCount) && v.iterateCount >= 1 && v.iterateCount <= MAX_ITERATE_COUNT) out.iterateCount = v.iterateCount;
  if (own(v, 'iterateDelta') && typeof v.iterateDelta === 'number' && Number.isFinite(v.iterateDelta) && v.iterateDelta >= 0) out.iterateDelta = v.iterateDelta;
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Whether two calculation settings are the same (`undefined` is no settings). */
export function sameCalcSettings(a: CalcSettings | undefined, b: CalcSettings | undefined): boolean {
  const ka = a ? Object.keys(a) : [];
  const kb = b ? Object.keys(b) : [];
  return ka.length === kb.length && ka.every((k) => (a as Record<string, unknown>)[k] === (b as Record<string, unknown> | undefined)?.[k]);
}

/** The most a row height or column width may be, in pixels (a collaborator's value above it is cut to it). */
export const MAX_LINE_SIZE = 10_000;

/** A whole number from 0 to `max` (a count of rows or columns), or `undefined` for anything else (NaN, a float, a negative, a string, above `max`). */
export function sanitizeCount(value: unknown, max: number): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value <= max ? value : undefined;
}

/** A row count: a whole number from 0 to Excel's row limit, or `undefined`. */
export const sanitizeRowCount = (value: unknown): number | undefined => sanitizeCount(value, MAX_SHEET_ROWS);

/** A column count: a whole number from 0 to Excel's column limit, or `undefined`. */
export const sanitizeColCount = (value: unknown): number | undefined => sanitizeCount(value, MAX_SHEET_COLS);

/** A frozen row/column count: a whole number kept below the sheet's own count (a sheet cannot freeze all its rows), `undefined` for 0 or anything else. */
export function sanitizeFrozen(value: unknown, sheetCount: number): number | undefined {
  const n = sanitizeCount(value, Number.MAX_SAFE_INTEGER);
  if (n === undefined) return undefined;
  const clamped = Math.min(n, sheetCount - 1);
  return clamped > 0 ? clamped : undefined;
}

/** A row height or column width in pixels: a finite number above 0, cut to {@link MAX_LINE_SIZE}; `undefined` for anything else. */
export function sanitizeSize(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) && value > 0 ? Math.min(value, MAX_LINE_SIZE) : undefined;
}

/** The most sort keys a sheet keeps. */
export const MAX_SORT_KEYS = 64;

const SORT_DIRECTIONS: ReadonlySet<string> = new Set(['asc', 'desc']);

/** The sort keys of a value: an array of up to {@link MAX_SORT_KEYS} `{ column, direction }` entries with a valid column and an `asc`/`desc` direction (others are dropped, fresh objects are returned); `undefined` when none remain. */
export function sanitizeSortOrder(value: unknown): SortOrder[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const out: SortOrder[] = [];
  for (let i = 0; i < value.length && i < MAX_SORT_KEYS; i++) {
    const entry: unknown = value[i];
    if (typeof entry !== 'object' || entry === null) continue;
    const column = sanitizeCount((entry as { column?: unknown }).column, MAX_SHEET_COLS - 1);
    const direction = (entry as { direction?: unknown }).direction;
    if (column === undefined || typeof direction !== 'string' || !SORT_DIRECTIONS.has(direction)) continue;
    out.push({ column, direction: direction as SortOrder['direction'] });
  }
  return out.length > 0 ? out : undefined;
}
