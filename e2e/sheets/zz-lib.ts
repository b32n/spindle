// TEMPORARY (removed before the pull request is final): variants of the chart geometry, and the in-situ profile run inside the S-FIO-38 worker.
import type { Browser } from '@playwright/test';
import { renderChartImage, type ChartKind } from '../../packages/shared/src/chart';

const BOX: [number, number] = [800, 500];
export const chartOf = (kind: ChartKind, series: number, n: number): string =>
  renderChartImage(
    {
      kind,
      title: 'Sales',
      legend: series > 1,
      categories: Array.from({ length: n }, (_, i) => `C${i + 1}`),
      series: Array.from({ length: series }, (_, k) => ({
        name: `S${k + 1}`,
        values: Array.from({ length: n }, (_, i) => ((i * 7 + k * 3) % 23) + 1),
      })),
    },
    { width: BOX[0], height: BOX[1] }
  ).svg;

const SLICE =
  /<path d="M([\d.-]+) ([\d.-]+) L([\d.-]+) ([\d.-]+) A[^"]*" fill="(#[0-9a-f]{6})" stroke="#ffffff"\/>/g;
const DIVIDERS = /<path d="[^"]*" fill="none" stroke="#ffffff"\/>/;
// the renderer's pie (slices without a stroke, one path of dividers) as it was: each slice stroked, no dividers
export const pieOld = (svg: string): string =>
  svg
    .replace(DIVIDERS, '')
    .replace(/(<path d="[^"]* A[^"]*" fill="#[0-9a-f]{6})"\/>/g, '$1" stroke="#ffffff"/>');
export const pieNoStroke = (svg: string): string => svg.replace(DIVIDERS, '');
// slices as cubic curves (a quarter turn each at most), dividers kept
export const pieCubics = (svg: string): string =>
  svg.replace(
    /M([\d.-]+) ([\d.-]+) L([\d.-]+) ([\d.-]+) A([\d.]+) ([\d.]+) 0 (\d) 1 ([\d.-]+) ([\d.-]+) Z"/g,
    (_m, cx, cy, x0, y0, r, _r2, _l, x1, y1) => {
      const [CX, CY, X0, Y0, R, X1, Y1] = [cx, cy, x0, y0, r, x1, y1].map(Number);
      const a0 = Math.atan2(Y0 - CY, X0 - CX);
      let a1 = Math.atan2(Y1 - CY, X1 - CX);
      if (a1 <= a0) a1 += Math.PI * 2;
      const steps = Math.max(1, Math.ceil((a1 - a0) / (Math.PI / 2)));
      let d = `M${cx} ${cy} L${x0} ${y0}`;
      for (let i = 0; i < steps; i++) {
        const sa = a0 + ((a1 - a0) * i) / steps;
        const ea = a0 + ((a1 - a0) * (i + 1)) / steps;
        const p = (a: number): [number, number] => [CX + R * Math.cos(a), CY + R * Math.sin(a)];
        const k = (4 / 3) * Math.tan((ea - sa) / 4) * R;
        const [ps, pe] = [p(sa), p(ea)];
        d += ` C${(ps[0] - k * Math.sin(sa)).toFixed(2)} ${(ps[1] + k * Math.cos(sa)).toFixed(2)} ${(pe[0] + k * Math.sin(ea)).toFixed(2)} ${(pe[1] - k * Math.cos(ea)).toFixed(2)} ${pe[0].toFixed(2)} ${pe[1].toFixed(2)}`;
      }
      return `${d} Z"`;
    }
  );
void SLICE;
export const dotsArcs = (svg: string): string => {
  const byColor = new Map<string, string>();
  const rest = svg.replace(
    /<circle cx="([\d.-]+)" cy="([\d.-]+)" r="3" fill="(#[0-9a-f]{6})"\/>/g,
    (_m, cx, cy, fill) => {
      const [x, y] = [Number(cx), Number(cy)];
      byColor.set(fill, (byColor.get(fill) ?? '') + `M${x - 3} ${y}a3 3 0 1 0 6 0a3 3 0 1 0 -6 0Z`);
      return '';
    }
  );
  return rest.replace(
    '</svg>',
    `${[...byColor].map(([c, d]) => `<path fill="${c}" d="${d}"/>`).join('')}</svg>`
  );
};

export const dotsSquares = (svg: string): string => {
  const byColor = new Map<string, string>();
  const rest = svg.replace(
    /<circle cx="([\d.-]+)" cy="([\d.-]+)" r="3" fill="(#[0-9a-f]{6})"\/>/g,
    (_m, cx, cy, fill) => {
      const [x, y] = [Number(cx), Number(cy)];
      byColor.set(fill, (byColor.get(fill) ?? '') + `M${x - 3} ${y - 3}h6v6h-6Z`);
      return '';
    }
  );
  return rest.replace(
    '</svg>',
    `${[...byColor].map(([c, d]) => `<path fill="${c}" d="${d}"/>`).join('')}</svg>`
  );
};
export const noDots = (svg: string): string => svg.replace(/<circle [^>]*\/>/g, '');
export const bevel = (svg: string): string =>
  svg.replace(/stroke-width="2"\/>/g, 'stroke-width="2" stroke-linejoin="bevel"/>');

type Phases = [number, number, number];
const paint = async (b: Browser, svg: string): Promise<Phases> => {
  const c = await b.newContext();
  try {
    return await (
      await c.newPage()
    ).evaluate(
      async ({ svg, w, h }) => {
        const t0 = performance.now();
        const img = new Image();
        img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
        await img.decode();
        const t1 = performance.now();
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        (canvas.getContext('2d') as CanvasRenderingContext2D).drawImage(img, 0, 0, w, h);
        const t2 = performance.now();
        canvas.toDataURL('image/png');
        const t3 = performance.now();
        return [t1 - t0, t2 - t1, t3 - t2].map(Math.round) as Phases;
      },
      { svg, w: BOX[0], h: BOX[1] }
    );
  } finally {
    await c.close();
  }
};
const sum = (p: Phases): number => p[0] + p[1] + p[2];

/** In the worker of S-FIO-38 (the page of its beforeEach open): each variant five cold paints, three passes. */
export async function insitu(browser: Browser, browserName: string): Promise<void> {
  const pie12 = chartOf('pie', 1, 12);
  const line107 = chartOf('line', 1, 107);
  const cases: [string, string][] = [
    ['pie12 old (each slice stroked)', pieOld(pie12)],
    ['pie12 renderer (dividers)', pie12],
    ['pie12 no stroke', pieNoStroke(pie12)],
    ['pie12 cubics + dividers', pieCubics(pie12)],
    ['line107 current', line107],
    ['line107 dots as arcs', dotsArcs(line107)],
    ['line107 dots as squares', dotsSquares(line107)],
    ['line107 no dots', noDots(line107)],
    ['line107 bevel joins', bevel(line107)],
    ['col178', chartOf('column', 1, 178)],
  ];
  for (let pass = 0; pass < 3; pass++)
    for (const [name, svg] of cases) {
      const r: Phases[] = [];
      for (let k = 0; k < 5; k++) r.push(await paint(browser, svg));
      console.log(
        `PROFI ${browserName} pass${pass} ${name}: totals ${r.map(sum)} phases ${JSON.stringify(r)}`
      );
    }
}

/** Before the gate: five cold paints of one filled arc path, then of the first pie: does the first arc in the process pay, and not the pie? */
export async function probe(browser: Browser, browserName: string): Promise<void> {
  const arc = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 1000"><path fill="#369" d="M500 500 L800 500 A300 300 0 0 1 500 800 Z"/></svg>`;
  for (const [name, svg] of [
    ['arc', arc],
    ['pie12', chartOf('pie', 1, 12)],
  ] as const) {
    const r: Phases[] = [];
    for (let k = 0; k < 5; k++) r.push(await paint(browser, svg));
    console.log(`PROFP ${browserName} ${name}: totals ${r.map(sum)} phases ${JSON.stringify(r)}`);
  }
}

/** The families of S-FIO-38 as the gate builds them, six more passes of five cold paints each, in the worker of the gate. */
export async function repeatGate(browser: Browser, browserName: string): Promise<void> {
  const families: [string, string][] = [
    ['column 1x178', chartOf('column', 1, 178)],
    ['column 4x43', chartOf('column', 4, 43)],
    ['bar 2x88', chartOf('bar', 2, 88)],
    ['line 1x107', chartOf('line', 1, 107)],
    ['line 3x34', chartOf('line', 3, 34)],
    ['pie 12', chartOf('pie', 1, 12)],
    ['column 2x4', chartOf('column', 2, 4)],
    ['line 2x12', chartOf('line', 2, 12)],
    ['pie 3', chartOf('pie', 1, 3)],
    ['line 20x2', chartOf('line', 20, 2)],
    ['line 24x1', chartOf('line', 24, 1)],
    ['column 24x2', chartOf('column', 24, 2)],
  ];
  for (let pass = 0; pass < 6; pass++)
    for (const [name, svg] of families) {
      const r: Phases[] = [];
      for (let k = 0; k < 5; k++) r.push(await paint(browser, svg));
      console.log(`PROFR ${browserName} pass${pass} ${name}: totals ${r.map(sum)}`);
    }
}

export const dotsRects = (svg: string): string =>
  svg.replace(
    /<circle cx="([\d.-]+)" cy="([\d.-]+)" r="3" fill="(#[0-9a-f]{6})"\/>/g,
    (_m, cx, cy, fill) =>
      `<rect x="${Number(cx) - 3}" y="${Number(cy) - 3}" width="6" height="6" fill="${fill}"/>`
  );

/** Variants of the line charts (the slowest family) in the worker of the gate, six interleaved passes of five cold paints each. */
export async function lineVariants(browser: Browser, browserName: string): Promise<void> {
  const l1 = chartOf('line', 1, 107);
  const l3 = chartOf('line', 3, 34);
  const l2 = chartOf('line', 2, 12);
  const cases: [string, string][] = [];
  for (const [n, svg] of [
    ['1x107', l1],
    ['3x34', l3],
    ['2x12', l2],
  ] as const) {
    cases.push(
      [`line ${n} current`, svg],
      [`line ${n} rect dots`, dotsRects(svg)],
      [`line ${n} arc dots`, dotsArcs(svg)],
      [`line ${n} rect dots+bevel`, bevel(dotsRects(svg))],
      [`line ${n} no dots`, noDots(svg)]
    );
  }
  for (let pass = 0; pass < 6; pass++)
    for (const [name, svg] of cases) {
      const r: Phases[] = [];
      for (let k = 0; k < 5; k++) r.push(await paint(browser, svg));
      console.log(`PROFV ${browserName} pass${pass} ${name}: totals ${r.map(sum)}`);
    }
}
