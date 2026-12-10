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
// the slices without their own stroke
export const pieNoStroke = (svg: string): string => svg.replace(/ stroke="#ffffff"/g, '');
// the slices without a stroke and one path of the radial dividers, stroked once
export const pieDividers = (svg: string): string => {
  let d = '';
  const rest = pieNoStroke(svg).replace(
    /<path d="M([\d.-]+) ([\d.-]+) L([\d.-]+) ([\d.-]+) A/g,
    (m, cx, cy, x, y) => {
      d += `M${cx} ${cy}L${x} ${y}`;
      return m;
    }
  );
  return rest.replace('</svg>', `<path fill="none" stroke="#ffffff" d="${d}"/></svg>`);
};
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
    ['pie12 current', pie12],
    ['pie12 no stroke', pieNoStroke(pie12)],
    ['pie12 dividers', pieDividers(pie12)],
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
