// Axis scale helpers of the read-only chart renderer: pure, deterministic number work.

export interface NiceScale {
  min: number;
  max: number;
  step: number;
  ticks: number[];
}

const clean = (n: number): number => Number(n.toPrecision(12));

/** A round step (1, 2, 5 times a power of ten) that covers `range` in about `target` intervals. */
function niceStep(range: number, target: number): number {
  const raw = range / target;
  const pow = Math.pow(10, Math.floor(Math.log10(raw)));
  const f = raw / pow;
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * pow;
}

/**
 * A scale covering [lo, hi] with round tick values. A flat or empty range widens to a unit span; non-finite input
 * counts as 0. The result always contains both bounds and has at least two ticks.
 */
export function niceScale(lo: number, hi: number, target = 5): NiceScale {
  let a = Number.isFinite(lo) ? lo : 0;
  let b = Number.isFinite(hi) ? hi : 0;
  if (a > b) [a, b] = [b, a];
  // a span that overflows to Infinity would poison the step: clamp the bounds
  if (!Number.isFinite(b - a)) {
    a = Math.max(a, -1e300);
    b = Math.min(b, 1e300);
  }
  if (a === b) {
    if (a === 0) b = 1;
    else if (a > 0) a = 0;
    else b = 0;
  }
  const step = niceStep(b - a, Math.max(1, target));
  let min = clean(Math.floor(a / step) * step);
  let max = clean(Math.ceil(b / step) * step);
  // a range far below the magnitude of its values loses its ticks to rounding: fall back to the bounds
  if (!(max > min) || (max - min) / step > 64) return { min: a, max: b, step: b - a, ticks: [a, b] };
  [min, max] = [Math.min(min, a), Math.max(max, b)];
  const ticks: number[] = [];
  const count = Math.round((max - min) / step);
  for (let i = 0; i <= count; i++) ticks.push(clean(min + i * step));
  return { min, max, step, ticks };
}

/** A tick or value label: at most 6 significant digits, no exponent for ordinary magnitudes. */
export function formatNumber(n: number): string {
  if (!Number.isFinite(n)) return '';
  const s = String(Number(n.toPrecision(6)));
  if (!/e/i.test(s)) return s;
  return n.toExponential(2).replace(/\.?0+e/, 'e').replace('e+', 'e');
}
