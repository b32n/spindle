import type { XlsxCalcProperties } from '@b32nio/spindle-shared/export/xlsx';

/** Most iterations Excel allows for a circular reference. */
export const MAX_ITERATE_COUNT = 32767;

const CALC_MODES: ReadonlySet<string> = new Set(['auto', 'manual', 'autoNoTable']);
const REF_MODES: ReadonlySet<string> = new Set(['A1', 'R1C1']);
const BOOLEANS = ['iterate', 'fullCalcOnLoad', 'calcOnSave', 'fullPrecision', 'concurrentCalc', 'forceFullCalc'] as const;

/**
 * The attributes of a `<calcPr>` element for these calculation settings, or `undefined` when there is nothing to write beyond what
 * the writer already does. Every attribute is checked against ECMA-376 and Excel's ranges (`calcMode` one of three words, `refMode`
 * `A1` or `R1C1`, `iterateCount` a whole number 1 to 32767, `iterateDelta` a finite number of 0 or more, the rest booleans): the settings
 * can come from a peer or a saved document, and anything else is left out rather than written. `calcId` is the one the writer
 * always uses, and `fullCalcOnLoad` is `1` (Excel recalculates the file when it opens it) unless the settings say `false` (the writer also sets it when there are no settings to write).
 */
export function calcPrAttributes(calc: XlsxCalcProperties | undefined): string | undefined {
  if (calc === undefined || typeof calc !== 'object' || calc === null) return undefined;
  const out: string[] = [];
  const own = (k: string): boolean => Object.prototype.hasOwnProperty.call(calc, k);
  const c = calc as Record<string, unknown>;
  if (own('calcMode') && typeof c.calcMode === 'string' && CALC_MODES.has(c.calcMode)) out.push(`calcMode="${c.calcMode}"`);
  if (own('refMode') && typeof c.refMode === 'string' && REF_MODES.has(c.refMode)) out.push(`refMode="${c.refMode}"`);
  for (const key of BOOLEANS) if (own(key) && typeof c[key] === 'boolean' && !(key === 'fullCalcOnLoad' && c[key])) out.push(`${key}="${c[key] ? 1 : 0}"`);
  if (own('iterateCount') && typeof c.iterateCount === 'number' && Number.isInteger(c.iterateCount) && c.iterateCount >= 1 && c.iterateCount <= MAX_ITERATE_COUNT) out.push(`iterateCount="${c.iterateCount}"`);
  if (own('iterateDelta') && typeof c.iterateDelta === 'number' && Number.isFinite(c.iterateDelta) && c.iterateDelta >= 0) out.push(`iterateDelta="${c.iterateDelta}"`);
  if (out.length === 0) return undefined;
  // only an explicit `false` turns the recalculation on open off (the writer asks for it in every file), so `true` is the same as nothing said
  if (!(own('fullCalcOnLoad') && c.fullCalcOnLoad === false)) out.push('fullCalcOnLoad="1"');
  return ['calcId="171027"', ...out].join(' ');
}
