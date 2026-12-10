// TEMPORARY profile sweep (removed before the PR is final): the phases of the first paint of chart and clip variants, per engine, in fresh processes and in fresh contexts of one process.
import { test } from '@playwright/test';
import { renderChartImage, type ChartKind } from '../../packages/shared/src/chart';

const NS = 'xmlns="http://www.w3.org/2000/svg"';
const BOX: [number, number] = [800, 500];
const chartOf = (kind: ChartKind, series: number, n: number): string =>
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

// pie slices rewritten: arcs as cubics or as lines; no stroke
const ARC = /A([\d.]+) ([\d.]+) 0 (\d) 1 ([\d.-]+) ([\d.-]+) Z"/g;
const pieWith = (svg: string, how: 'cubic' | 'poly' | 'nostroke'): string => {
  if (how === 'nostroke') return svg.replace(/ stroke="#ffffff"/g, '');
  return svg.replace(
    /M([\d.-]+) ([\d.-]+) L([\d.-]+) ([\d.-]+) A([\d.]+) ([\d.]+) 0 (\d) 1 ([\d.-]+) ([\d.-]+) Z"/g,
    (_m, cx, cy, x0, y0, r, _r2, _l, x1, y1) => {
      const [CX, CY, X0, Y0, R, X1, Y1] = [cx, cy, x0, y0, r, x1, y1].map(Number);
      const a0 = Math.atan2(Y0 - CY, X0 - CX);
      let a1 = Math.atan2(Y1 - CY, X1 - CX);
      if (a1 <= a0) a1 += Math.PI * 2;
      const steps =
        how === 'poly'
          ? Math.max(2, Math.ceil(((a1 - a0) * 180) / Math.PI / 4))
          : Math.max(1, Math.ceil((a1 - a0) / (Math.PI / 2)));
      let d = `M${cx} ${cy} L${x0} ${y0}`;
      for (let i = 0; i < steps; i++) {
        const s = a0 + ((a1 - a0) * i) / steps;
        const e = a0 + ((a1 - a0) * (i + 1)) / steps;
        const p = (a: number): [number, number] => [CX + R * Math.cos(a), CY + R * Math.sin(a)];
        if (how === 'poly') d += ` L${p(e)[0].toFixed(2)} ${p(e)[1].toFixed(2)}`;
        else {
          const k = (4 / 3) * Math.tan((e - s) / 4) * R;
          const [ps, pe] = [p(s), p(e)];
          d += ` C${(ps[0] - k * Math.sin(s)).toFixed(2)} ${(ps[1] + k * Math.cos(s)).toFixed(2)} ${(pe[0] + k * Math.sin(e)).toFixed(2)} ${(pe[1] - k * Math.cos(e)).toFixed(2)} ${pe[0].toFixed(2)} ${pe[1].toFixed(2)}`;
        }
      }
      return `${d} Z"`;
    }
  );
};
void ARC;

// line dots (circles) of a series batched into one path, as arcs, or as squares
const dotsBatched = (svg: string, how: 'arc' | 'square'): string => {
  const byColor = new Map<string, string>();
  const rest = svg.replace(
    /<circle cx="([\d.-]+)" cy="([\d.-]+)" r="3" fill="(#[0-9a-f]{6})"\/>/g,
    (_m, cx, cy, fill) => {
      const [x, y] = [Number(cx), Number(cy)];
      byColor.set(
        fill,
        (byColor.get(fill) ?? '') +
          (how === 'arc'
            ? `M${x - 3} ${y}a3 3 0 1 0 6 0a3 3 0 1 0 -6 0Z`
            : `M${x - 3} ${y - 3}h6v6h-6Z`)
      );
      return '';
    }
  );
  return rest.replace(
    '</svg>',
    `${[...byColor].map(([c, d]) => `<path fill="${c}" d="${d}"/>`).join('')}</svg>`
  );
};
const noDots = (svg: string): string => svg.replace(/<circle [^>]*\/>/g, '');
// column rects batched into one path for each fill (the first rect, the background, kept)
const rectsBatched = (svg: string): string => {
  const byColor = new Map<string, string>();
  let first = true;
  const rest = svg.replace(
    /<rect x="([\d.-]+)" y="([\d.-]+)" width="([\d.-]+)" height="([\d.-]+)" fill="(#[0-9a-f]{6})"\/>/g,
    (m, x, y, w, h, fill) => {
      if (first) {
        first = false;
        return m;
      }
      byColor.set(fill, (byColor.get(fill) ?? '') + `M${x} ${y}h${w}v${h}h-${w}Z`);
      return '';
    }
  );
  return rest.replace(
    '</svg>',
    `${[...byColor].map(([c, d]) => `<path fill="${c}" d="${d}"/>`).join('')}</svg>`
  );
};
const linesBatched = (svg: string): string => {
  const byColor = new Map<string, string>();
  const rest = svg.replace(
    /<line x1="([\d.-]+)" y1="([\d.-]+)" x2="([\d.-]+)" y2="([\d.-]+)" stroke="(#[0-9a-f]{6})"\/>/g,
    (_m, x1, y1, x2, y2, c) => {
      byColor.set(c, (byColor.get(c) ?? '') + `M${x1} ${y1}L${x2} ${y2}`);
      return '';
    }
  );
  return rest.replace(
    '</svg>',
    `${[...byColor].map(([c, d]) => `<path fill="none" stroke="${c}" d="${d}"/>`).join('')}</svg>`
  );
};

let seed = 1;
const rnd = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 1000;
const lpath = (n: number): string => {
  seed = 1;
  let d = 'M1 1 L';
  for (let i = 0; i < n; i++) d += `${rnd()} ${rnd()} `;
  return d;
};
const doc = (body: string, defs = ''): string =>
  `<svg ${NS} viewBox="0 0 1000 1000"><defs>${defs}</defs>${body}</svg>`;
const clipped = (clip: string, uses = 3): string =>
  doc(
    Array.from(
      { length: uses },
      () => '<rect clip-path="url(#c)" width="1000" height="1000" fill="#369"/>'
    ).join(''),
    `<clipPath id="c">${clip}</clipPath>`
  );
const stops = (n: number): string =>
  Array.from(
    { length: n },
    (_, i) =>
      `<stop offset="${(i / n).toFixed(4)}" stop-color="#${((i * 977) % 4096).toString(16).padStart(3, '0')}"/>`
  ).join('');

const pie5 = chartOf('pie', 1, 5);
const pie12 = chartOf('pie', 1, 12);
const line69 = chartOf('line', 1, 69);
const col116 = chartOf('column', 1, 116);
const V: Record<string, string> = {
  'blank: one rect': doc('<rect width="1000" height="1000" fill="#369"/>'),
  'pie5 current': pie5,
  'pie12 current': pie12,
  'pie5 no stroke': pieWith(pie5, 'nostroke'),
  'pie5 cubics': pieWith(pie5, 'cubic'),
  'pie5 polygons': pieWith(pie5, 'poly'),
  'pie12 cubics': pieWith(pie12, 'cubic'),
  'pie12 polygons': pieWith(pie12, 'poly'),
  'one circle (a dot)': doc('<circle cx="500" cy="500" r="300" fill="#369" stroke="#fff"/>'),
  'one path of lines, fill + stroke': doc(`<path fill="#369" stroke="#fff" d="${lpath(8)}Z"/>`),
  'one path with an arc, fill only': doc(
    '<path fill="#369" d="M500 500 L800 500 A300 300 0 0 1 500 800 Z"/>'
  ),
  'one path with an arc, fill + stroke': doc(
    '<path fill="#369" stroke="#fff" d="M500 500 L800 500 A300 300 0 0 1 500 800 Z"/>'
  ),
  'line69 current': line69,
  'line69 dots as paths of arcs': dotsBatched(line69, 'arc'),
  'line69 dots as paths of squares': dotsBatched(line69, 'square'),
  'line69 no dots': noDots(line69),
  'column116 current': col116,
  'column116 rects as one path': rectsBatched(col116),
  'column116 lines as one path': linesBatched(col116),
  'line69 lines as one path': linesBatched(line69),
  'clip of one path, 4 segments, 3 uses': clipped(`<path d="${lpath(4)}"/>`),
  'clip of one path, 14 segments, 3 uses': clipped(`<path d="${lpath(14)}"/>`),
  'clip of one rect, 3 uses': clipped('<rect width="500" height="500"/>'),
  'clip of one circle, 3 uses': clipped('<circle cx="500" cy="500" r="300"/>'),
  'clip of one path, 14 segments, 1 use': clipped(`<path d="${lpath(14)}"/>`, 1),
  'linear gradient 2 stops, one rect': doc(
    '<rect width="1000" height="1000" fill="url(#g)"/>',
    `<linearGradient id="g">${stops(2)}</linearGradient>`
  ),
  'opacity .6 on one rect': doc('<rect width="1000" height="1000" fill="#369" opacity=".6"/>'),
  'radial gradient 2 stops, one rect': doc(
    '<rect width="1000" height="1000" fill="url(#g)"/>',
    `<radialGradient id="g">${stops(2)}</radialGradient>`
  ),
};

type Phases = [number, number, number];
type Br = import('@playwright/test').Browser;
const paint = async (b: Br, svg: string): Promise<Phases> => {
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
        return [t1 - t0, t2 - t1, t3 - t2].map(Math.round) as [number, number, number];
      },
      { svg, w: BOX[0], h: BOX[1] }
    );
  } finally {
    await c.close();
  }
};
const sum = (p: Phases): number => p[0] + p[1] + p[2];
const five = async (b: Br, svg: string): Promise<Phases[]> => {
  const out: Phases[] = [];
  for (let k = 0; k < 5; k++) out.push(await paint(b, svg));
  return out;
};

const col178 = chartOf('column', 1, 178);
const col4 = chartOf('column', 4, 43);
const bar2 = chartOf('bar', 2, 88);
const line107 = chartOf('line', 1, 107);
const line3 = chartOf('line', 3, 34);
const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));
// Node-side CPU work, as the gate's `largest` search does between families
const busy = (ms: number): void => {
  const t = Date.now();
  while (Date.now() - t < ms)
    renderChartImage(
      {
        kind: 'column',
        title: 'x',
        legend: false,
        categories: Array.from({ length: 400 }, (_, i) => `C${i}`),
        series: [{ name: 'S', values: Array.from({ length: 400 }, (_, i) => i % 23) }],
      },
      { width: 800, height: 500 }
    );
};
const GAPS: Record<string, () => Promise<void>> = {
  'no gap': async () => undefined,
  'idle 3s': () => sleep(3000),
  'node busy 3s': async () => busy(3000),
};

test('PROFILE D: the first five paints after a gap (none, idle, node busy) on the shared browser: does the first follow the gap, not the content?', async ({
  browser,
  browserName,
}) => {
  test.setTimeout(900_000);
  const cases: [string, string][] = [
    ['pie12 current', pie12],
    ['pie12 no stroke', pieWith(pie12, 'nostroke')],
    ['line107 current', line107],
    ['line107 dots as arcs', dotsBatched(line107, 'arc')],
    ['col178', col178],
  ];
  for (let rep = 0; rep < 4; rep++)
    for (const [gap, run] of Object.entries(GAPS))
      for (const [name, svg] of cases) {
        await run();
        const r = await five(browser, svg);
        console.log(
          `PROFD ${browserName} rep${rep} gap[${gap}] ${name}: totals ${r.map(sum)} phases ${JSON.stringify(r)}`
        );
      }
});

test('PROFILE E: raster pipelines on the shared browser, five cold each (decode+draw+encode to a bitmap URL)', async ({
  browser,
  browserName,
}) => {
  test.setTimeout(900_000);
  const cases: [string, string][] = [
    ['blank', V['blank: one rect']],
    ['pie12', pie12],
    ['line107', line107],
    ['col178', col178],
  ];
  const pipes = [
    'dataurl',
    'toBlob',
    'bitmap+dataurl',
    'offscreen blob',
    'jpeg dataurl',
    'half size dataurl',
  ];
  for (let rep = 0; rep < 3; rep++)
    for (const pipe of pipes)
      for (const [name, svg] of cases) {
        const out: number[] = [];
        for (let k = 0; k < 5; k++) {
          const c = await browser.newContext();
          try {
            out.push(
              await (
                await c.newPage()
              ).evaluate(
                async ({ svg, w, h, pipe }) => {
                  const t0 = performance.now();
                  const img = new Image();
                  img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
                  await img.decode();
                  const half = pipe === 'half size dataurl';
                  const [cw, ch] = half ? [w / 2, h / 2] : [w, h];
                  try {
                    if (pipe === 'offscreen blob') {
                      const oc = new OffscreenCanvas(cw, ch);
                      (oc.getContext('2d') as OffscreenCanvasRenderingContext2D).drawImage(
                        img,
                        0,
                        0,
                        cw,
                        ch
                      );
                      await oc.convertToBlob({ type: 'image/png' });
                    } else {
                      let src: CanvasImageSource = img;
                      if (pipe === 'bitmap+dataurl')
                        src = await createImageBitmap(img, { resizeWidth: cw, resizeHeight: ch });
                      const canvas = document.createElement('canvas');
                      canvas.width = cw;
                      canvas.height = ch;
                      (canvas.getContext('2d') as CanvasRenderingContext2D).drawImage(
                        src,
                        0,
                        0,
                        cw,
                        ch
                      );
                      if (pipe === 'toBlob')
                        await new Promise<void>((res) => canvas.toBlob(() => res(), 'image/png'));
                      else canvas.toDataURL(pipe === 'jpeg dataurl' ? 'image/jpeg' : 'image/png');
                    }
                  } catch (e) {
                    return -1;
                  }
                  return Math.round(performance.now() - t0);
                },
                { svg, w: BOX[0], h: BOX[1], pipe }
              )
            );
          } finally {
            await c.close();
          }
        }
        console.log(`PROFE ${browserName} rep${rep} ${pipe} ${name}: ${out}`);
      }
});
