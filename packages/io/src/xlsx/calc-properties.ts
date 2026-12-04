import type { XlsxCalcProperties } from '@b32nio/spindle-shared/export/xlsx';

/** Most iterations Excel allows for a circular reference. */
export const MAX_ITERATE_COUNT = 32767;

const CALC_MODES: ReadonlySet<string> = new Set(['auto', 'manual', 'autoNoTable']);
const REF_MODES: ReadonlySet<string> = new Set(['A1', 'R1C1']);
const BOOLEANS = ['iterate', 'fullCalcOnLoad', 'calcOnSave', 'fullPrecision', 'concurrentCalc', 'forceFullCalc'] as const;

/**
 * The attributes of a `<calcPr>` element for these calculation settings, or `undefined` when there is nothing to write beyond the
 * `calcId` the writer always writes. Every attribute is checked against ECMA-376 and Excel's ranges (`calcMode` one of three words, `refMode`
 * `A1` or `R1C1`, `iterateCount` a whole number 1 to 32767, `iterateDelta` a finite number of 0 or more, the rest booleans): the settings
 * can come from a peer or a saved document, and anything else is left out rather than written. `calcId` is the one the writer always uses.
 * `fullCalcOnLoad` is written as the settings have it (`1` for true, `0` for false); when they say nothing it is `1` only if the workbook
 * holds a formula the engine could not compute (`needsRecalculation`: the value in the file is the one the file had, so the program that opens
 * it should calculate) and the calculation is not manual (a manual workbook is never forced to recalculate), and absent otherwise.
 */
export function calcPrAttributes(calc: XlsxCalcProperties | undefined, needsRecalculation = false): string | undefined {
  const out: string[] = [];
  const c = (typeof calc === 'object' && calc !== null ? calc : {}) as Record<string, unknown>;
  const own = (k: string): boolean => Object.prototype.hasOwnProperty.call(c, k);
  if (own('calcMode') && typeof c.calcMode === 'string' && CALC_MODES.has(c.calcMode)) out.push(`calcMode="${c.calcMode}"`);
  if (own('refMode') && typeof c.refMode === 'string' && REF_MODES.has(c.refMode)) out.push(`refMode="${c.refMode}"`);
  for (const key of BOOLEANS) if (own(key) && typeof c[key] === 'boolean') out.push(`${key}="${c[key] ? 1 : 0}"`);
  if (own('iterateCount') && typeof c.iterateCount === 'number' && Number.isInteger(c.iterateCount) && c.iterateCount >= 1 && c.iterateCount <= MAX_ITERATE_COUNT) out.push(`iterateCount="${c.iterateCount}"`);
  if (own('iterateDelta') && typeof c.iterateDelta === 'number' && Number.isFinite(c.iterateDelta) && c.iterateDelta >= 0) out.push(`iterateDelta="${c.iterateDelta}"`);
  const said = own('fullCalcOnLoad') && typeof c.fullCalcOnLoad === 'boolean';
  const manual = own('calcMode') && c.calcMode === 'manual';
  if (!said && needsRecalculation && !manual) out.push('fullCalcOnLoad="1"');
  if (out.length === 0) return undefined;
  return ['calcId="171027"', ...out].join(' ');
}
