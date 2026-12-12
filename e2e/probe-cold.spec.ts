import { test } from '@playwright/test';
import { chromium, firefox, webkit } from '@playwright/test';
import { renderChartImage, type ChartKind } from '../packages/shared/src/chart';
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
    { width: 800, height: 500 }
  ).svg;
const REALPIE = chartOf('pie', 1, 12);
const REALLINE = chartOf('line', 1, 107);
const REALCOL = chartOf('column', 1, 178);

// tmp measurement: the first paint of a primitive in a fresh browser process, with the stages split
const NS = 'xmlns="http://www.w3.org/2000/svg"';
const doc = (body: string, defs = ''): string =>
  `<svg ${NS} viewBox="0 0 800 500" width="800" height="500"><defs>${defs}</defs><rect width="800" height="500" fill="#fff"/>${body}</svg>`;
const slice = (i: number, n: number, mode: 'A' | 'L' | 'C'): string => {
  const cx = 400,
    cy = 261,
    r = 225;
  const a0 = (i / n) * Math.PI * 2 - Math.PI / 2,
    a1 = ((i + 1) / n) * Math.PI * 2 - Math.PI / 2;
  const p = (a: number): string =>
    `${(cx + r * Math.cos(a)).toFixed(2)} ${(cy + r * Math.sin(a)).toFixed(2)}`;
  let edge = '';
  if (mode === 'A') edge = `A${r} ${r} 0 0 1 ${p(a1)}`;
  else if (mode === 'L') edge = `L${p(a1)}`;
  else {
    const k = (4 / 3) * Math.tan((a1 - a0) / 4) * r;
    const c1 = `${(cx + r * Math.cos(a0) - k * Math.sin(a0)).toFixed(2)} ${(cy + r * Math.sin(a0) + k * Math.cos(a0)).toFixed(2)}`;
    const c2 = `${(cx + r * Math.cos(a1) + k * Math.sin(a1)).toFixed(2)} ${(cy + r * Math.sin(a1) - k * Math.cos(a1)).toFixed(2)}`;
    edge = `C${c1} ${c2} ${p(a1)}`;
  }
  return `<path d="M${cx} ${cy} L${p(a0)} ${edge} Z" fill="#${((i * 3731) % 4096).toString(16).padStart(3, '0')}"/>`;
};
const pie = (n: number, mode: 'A' | 'L' | 'C', lines = true): string =>
  doc(
    Array.from({ length: n }, (_, i) => slice(i, n, mode)).join('') +
      (lines
        ? Array.from({ length: n }, (_, i) => {
            const a = (i / n) * Math.PI * 2 - Math.PI / 2;
            return `<line x1="400" y1="261" x2="${(400 + 225 * Math.cos(a)).toFixed(2)}" y2="${(261 + 225 * Math.sin(a)).toFixed(2)}" stroke="#fff"/>`;
          }).join('')
        : '')
  );
const lpath = (n: number): string =>
  Array.from({ length: n }, (_, i) => `${i ? 'L' : 'M'}${(i * 137) % 800} ${(i * 251) % 500}`).join(
    ''
  ) + 'Z';
const clipped = (clip: string, uses = 3): string =>
  doc(
    Array.from(
      { length: uses },
      () => '<rect clip-path="url(#c)" width="800" height="500" fill="#369"/>'
    ).join(''),
    `<clipPath id="c">${clip}</clipPath>`
  );

const SVGS: Record<string, string> = {
  realPie: REALPIE,
  realPieNoLines: REALPIE.replace(/<line [^>]*\/>/g, ''),
  realPieNoPaths: REALPIE.replace(/<path [^>]*\/>/g, ''),
  realPieNoStrokeAttr: REALPIE.replace(/ stroke="#ffffff"/g, ''),
  realPieSameFill: REALPIE.replace(/fill="#[0-9a-f]{6}"\/>/g, 'fill="#369369"/>'),
  realPieArcsAsL: REALPIE.replace(/A225 225 0 0 1 /g, 'L'),
  realPieOnlyRect: REALPIE.replace(/<(line|path) [^>]*\/>/g, ''),
  realLine: REALLINE,
  realLineNoPoly: REALLINE.replace(/<polyline [^>]*\/>/g, ''),
  realLineNoLines: REALLINE.replace(/<line [^>]*\/>/g, ''),
  realCol: REALCOL,
  realColNoLines: REALCOL.replace(/<line [^>]*\/>/g, ''),
  realColNoRects: REALCOL.replace(/<rect x[^>]*\/>/g, ''),
  none: '',
  rect: doc(''),
  rects3: doc('<rect width="400" height="300" fill="#369"/>'.repeat(3)),
  lines: doc(
    Array.from(
      { length: 12 },
      (_, i) => `<line x1="400" y1="261" x2="${i * 60}" y2="20" stroke="#000"/>`
    ).join('')
  ),
  polyline: doc(
    '<polyline points="10,10 300,200 500,50 700,400" fill="none" stroke="#369" stroke-width="2"/>'
  ),
  tinyarc: doc('<path d="M10 10 L50 10 A40 40 0 0 1 90 50 Z" fill="#369"/>'),
  circle: doc('<circle cx="100" cy="100" r="50" fill="#369"/>'),
  tinyclip: clipped('<path d="M0 0 L200 0 L200 200 Z"/>', 1),
  tinyclipcircle: clipped('<circle cx="100" cy="100" r="50"/>', 1),
  opacity: doc('<g opacity=".6"><rect width="400" height="300" fill="#369"/></g>'),
  pieA: pie(12, 'A'),
  pieAnolines: pie(12, 'A', false),
  pieL: pie(12, 'L'),
  pieC: pie(12, 'C'),
  clipPath8: clipped(`<path d="${lpath(8)}"/>`),
  clipCircles: clipped(
    Array.from({ length: 8 }, (_, i) => `<circle cx="${i * 90}" cy="250" r="100"/>`).join('')
  ),
};

// pre (a first paint in the process) then target; the pairs
const PAIRS: Array<[string, string]> = Object.keys(SVGS)
  .filter((k) => k.startsWith('real'))
  .map((k) => ['none', k]);
const REPS = Number(process.env.PROBE_REPS ?? 6);

const paint = async (
  ctx: import('@playwright/test').BrowserContext,
  svg: string
): Promise<number[]> => {
  const page = await ctx.newPage();
  try {
    return await page.evaluate(async (s) => {
      const t0 = performance.now();
      const img = new Image();
      img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(s)}`;
      await img.decode();
      const t1 = performance.now();
      const canvas = document.createElement('canvas');
      canvas.width = 800;
      canvas.height = 500;
      (canvas.getContext('2d') as CanvasRenderingContext2D).drawImage(img, 0, 0, 800, 500);
      const t2 = performance.now();
      canvas.toDataURL('image/png');
      const t3 = performance.now();
      return [t3 - t0, t1 - t0, t2 - t1, t3 - t2];
    }, svg);
  } finally {
    await page.close();
  }
};

const run = async (browserName: 'chromium' | 'firefox' | 'webkit', tag: string): Promise<void> => {
  const type = { chromium, firefox, webkit }[browserName];
  for (let rep = 0; rep < REPS; rep++)
    for (const [pre, target] of PAIRS) {
      const b = await type.launch();
      try {
        let preT: number[] = [];
        if (pre !== 'none') {
          const c0 = await b.newContext();
          preT = await paint(c0, SVGS[pre]);
          await c0.close();
        }
        const c1 = await b.newContext();
        const t = await paint(c1, SVGS[target]);
        await c1.close();
        const c2 = await b.newContext();
        const t2 = await paint(c2, SVGS[target]);
        await c2.close();
        const f = (a: number[]): string => a.map((x) => Math.round(x)).join('/');
        console.log(
          `PROBE ${browserName} ${tag} pre=${pre} target=${target} pre[${f(preT)}] first[${f(t)}] second[${f(t2)}]`
        );
      } finally {
        await b.close();
      }
    }
};

test('probe nofix', async ({ browserName }) => {
  test.setTimeout(1_400_000);
  await run(browserName, 'nofix');
});

test('probe fix', async ({ browser: _b, browserName }) => {
  test.setTimeout(1_400_000);
  void _b;
  await run(browserName, 'fix');
});
