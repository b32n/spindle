import { test, webkit, type Browser } from '@playwright/test';
import {
  MAX_PIE_SLICES,
  chartPaintOver,
  renderChartImage,
  type ChartKind,
} from '../packages/shared/src/chart';
import { sniffImage, svgOverBudget } from '../packages/shared/src/image-sniff';

// tmp measurement: the sequence of S-FIO-38, with the stages of each paint split and one thing changed (VARIANT)
const VARIANT = process.env.VARIANT ?? 'asis';
const DPR1 = VARIANT === 'dpr1' || VARIANT === 'both';
if (VARIANT === 'novideo' || VARIANT === 'both')
  test.use({ video: 'off', trace: 'off', screenshot: 'off' });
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
const admittedAt = (svg: string, px: number, over = svgOverBudget): boolean => {
  const info = sniffImage(Buffer.from(svg));
  return info.refused === undefined && info.weight !== undefined && !over(info.weight, px);
};
const largest = (make: (n: number) => string, px: number, over = svgOverBudget): number => {
  let lo = 0;
  let hi = 1;
  while (hi < 8192 && admittedAt(make(hi), px, over)) [lo, hi] = [hi, hi * 2];
  while (hi - lo > 1) {
    const mid = (lo + hi) >> 1;
    if (admittedAt(make(mid), px, over)) lo = mid;
    else hi = mid;
  }
  return lo;
};
const TRIVIAL =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 500" width="800" height="500"><rect width="800" height="500" fill="#fff"/></svg>';

test('probe: the sequence of S-FIO-38', async ({ browser: fixtureBrowser, browserName }) => {
  let browser: Browser = fixtureBrowser;
  if (VARIANT === 'raw' || VARIANT === 'freshfam' || VARIANT === 'featraw')
    browser = await webkit.launch();
  test.setTimeout(600_000);
  const families: Array<[string, string]> = [];
  for (const [kind, series] of [
    ['column', 1],
    ['column', 4],
    ['bar', 2],
    ['line', 1],
    ['line', 3],
    ['pie', 1],
  ] as const) {
    const n = Math.min(
      kind === 'pie' ? MAX_PIE_SLICES : 2000,
      largest((k) => chartOf(kind, series, k), BOX[0] * BOX[1], chartPaintOver)
    );
    families.push([`${kind}${series}x${n}`, chartOf(kind, series, n)]);
  }
  for (const [kind, series, n] of [
    ['column', 2, 4],
    ['bar', 1, 6],
    ['line', 2, 12],
    ['pie', 1, 3],
  ] as const)
    families.push([`${kind}${series}x${n}o`, chartOf(kind, series, n)]);
  if (VARIANT === 'bisect') {
    const P = chartOf('pie', 1, 12);
    families.splice(
      0,
      families.length,
      ['pie', P],
      ['pieNoLines', P.replace(/<line [^>]*\/>/g, '')],
      ['pieNoStrokeAttr', P.replace(/ stroke="#ffffff"/g, '')],
      ['pieArcsAsL', P.replace(/A225 225 0 0 1 /g, 'L')],
      ['pieOnlyLines', P.replace(/<path [^>]*\/>/g, '')],
      ['pieOnlyRect', P.replace(/<(line|path) [^>]*\/>/g, '')],
      ['pieLinesWide', P.replace(/stroke="#ffffff"/g, 'stroke="#ffffff" stroke-width="3"')],
      ['pieLinesPaths', P.replace(/<line ([^>]*) stroke="#ffffff"\/>/g, '<path d="M$1"/>')],
      ['pie2', P.replace(/#4472c4/g, '#4472c5')]
    );
  }
  if (VARIANT === 'feat' || VARIANT === 'featraw') {
    const D = (b: string): string =>
      `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 500" width="800" height="500"><rect width="800" height="500" fill="#fff"/>${b}</svg>`;
    const slices = Array.from({ length: 12 }, (_, i) => {
      const a0 = (i / 12) * 6.2832,
        a1 = ((i + 1) / 12) * 6.2832;
      const p = (a: number): string =>
        `${(400 + 225 * Math.cos(a)).toFixed(1)} ${(261 + 225 * Math.sin(a)).toFixed(1)}`;
      return [
        `<path d="M400 261 L${p(a0)} A225 225 0 0 1 ${p(a1)} Z" fill="#${((i * 3731) % 4096).toString(16).padStart(3, '0')}"/>`,
        `<path d="M400 261 L${p(a0)} L${p(a1)} Z" fill="#${((i * 3731) % 4096).toString(16).padStart(3, '0')}"/>`,
      ];
    });
    const lines = Array.from(
      { length: 12 },
      (_, i) => `<line x1="400" y1="261" x2="${i * 60}" y2="20" stroke="#000"/>`
    ).join('');
    families.splice(
      0,
      families.length,
      ['f0rect', D('')],
      [
        'f1rects',
        D(
          '<rect width="400" height="300" fill="#369"/><rect width="300" height="200" fill="#963"/>'
        ),
      ],
      ['f2polygons', D(slices.map((x) => x[1]).join(''))],
      ['f3lines', D(lines)],
      [
        'f4polyline',
        D(
          '<polyline points="10,10 300,200 500,50 700,400" fill="none" stroke="#369" stroke-width="2"/>'
        ),
      ],
      ['f5arcs', D(slices.map((x) => x[0]).join(''))],
      ['f6pie', chartOf('pie', 1, 12)],
      ['f7line', chartOf('line', 1, 107)]
    );
  }
  if (VARIANT === 'merge' || VARIANT === 'nolines') {
    const merge = (svg: string): string => {
      const out: string[] = [];
      const by = new Map<string, string[]>();
      const re = /<line x1="([^"]+)" y1="([^"]+)" x2="([^"]+)" y2="([^"]+)" stroke="([^"]+)"\/>/g;
      let rest = svg.replace(re, (_m, x1, y1, x2, y2, c) => {
        by.set(c, [...(by.get(c) ?? []), `M${x1} ${y1}L${x2} ${y2}`]);
        return '';
      });
      if (VARIANT === 'merge')
        for (const [c, ds] of by) out.push(`<path d="${ds.join('')}" fill="none" stroke="${c}"/>`);
      return rest.replace('</svg>', `${out.join('')}</svg>`);
    };
    for (const f of families) f[1] = merge(f[1]);
  }
  if (VARIANT === 'urls') {
    const P = chartOf('pie', 1, 12);
    const L = chartOf('line', 1, 107);
    families.splice(0, families.length);
    for (let i = 0; i < 6; i++)
      families.push([`pieCopy${i}`, P.replace('</svg>', `<!--${i}-->` + '</svg>')]);
    for (let i = 0; i < 6; i++)
      families.push([`lineCopy${i}`, L.replace('</svg>', `<!--${i}-->` + '</svg>')]);
  }
  if (VARIANT.startsWith('clip')) {
    let seed = 1;
    const rnd = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) % 1000;
    const lpath = (n: number): string => {
      let d = 'M1 1 L';
      for (let i = 0; i < n; i++) d += `${rnd()} ${rnd()} `;
      return d;
    };
    const clipped = (clip: string, uses = 3): string =>
      `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 1000"><defs><clipPath id="c">${clip}</clipPath></defs>${Array.from({ length: uses }, () => '<rect clip-path="url(#c)" width="1000" height="1000" fill="#369"/>').join('')}</svg>`;
    const target = clipped(`<path d="${lpath(8)}"/>`);
    const circles = clipped(
      Array.from({ length: 3 }, () => `<circle cx="${rnd()}" cy="${rnd()}" r="300"/>`).join('')
    );
    const warmClip = clipped(`<path d="${lpath(8)}"/>`);
    const warmCircle = clipped('<circle cx="500" cy="500" r="300"/>');
    families.splice(0, families.length, ['clipOne', target], ['clipCircles', circles]);
    (globalThis as { WARMCLIP?: string[] }).WARMCLIP =
      VARIANT === 'clipstar400'
        ? [warmClip]
        : VARIANT === 'clipstar16'
          ? [warmClip]
          : VARIANT === 'clipboth400'
            ? [warmClip, warmCircle]
            : [];
  }
  if (VARIANT === 'pieFirst') families.unshift(families.splice(5, 1)[0]);
  if (VARIANT === 'pieOnly') families.splice(0, families.length, families[5], families[9]);
  const WARM1 =
    '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16"><defs><clipPath id="c"><path d="M0 0L16 0L16 8L8 16L0 16Z"/></clipPath></defs><g clip-path="url(#c)"><path d="M8 8L8 1A7 7 0 0 1 15 8Z" fill="#c00"/><path d="M8 8L15 8A7 7 0 0 1 8 15Z" fill="#06c" stroke="#fff" stroke-width="1"/></g></svg>';
  const WARMALL =
    '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16"><rect width="16" height="16" fill="#fff"/><rect x="1" y="1" width="3" height="5" fill="#4472c4"/><line x1="0" y1="2" x2="16" y2="2" stroke="#d9d9d9"/><polyline points="1,14 5,6 9,10 15,2" fill="none" stroke="#4472c4" stroke-width="2"/><path d="M8 8L8 1A7 7 0 0 1 15 8Z" fill="#c00"/></svg>';
  const paintSmall = async (svg: string): Promise<void> => {
    const fresh = await browser.newContext();
    try {
      await (
        await fresh.newPage()
      ).evaluate(async (s) => {
        const img = new Image();
        img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(s)}`;
        await img.decode();
        const c = document.createElement('canvas');
        c.width = 16;
        c.height = 16;
        (c.getContext('2d') as CanvasRenderingContext2D).drawImage(img, 0, 0, 16, 16);
        c.toDataURL('image/png');
      }, svg);
    } finally {
      await fresh.close();
    }
  };
  const WARMBIG =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 500" width="800" height="500"><rect width="800" height="500" fill="#fff"/><rect x="50" y="100" width="40" height="300" fill="#4472c4"/><line x1="36" y1="470" x2="786" y2="470" stroke="#d9d9d9"/><polyline points="39,452 140,329 240,206 340,82 440,364 540,241 640,118 740,399" fill="none" stroke="#ed7d31" stroke-width="2"/><path d="M300 261 L300 36 A225 225 0 0 1 495 148 Z" fill="#a5a5a5"/><path d="M300 261 L495 148 A225 225 0 0 1 200 460 Z" fill="#ffc000"/></svg>';
  const paintAt = async (svg: string, w: number, h: number): Promise<void> => {
    const fresh = await browser.newContext();
    try {
      await (
        await fresh.newPage()
      ).evaluate(
        async ({ s, w, h }) => {
          const img = new Image();
          img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(s)}`;
          await img.decode();
          const c = document.createElement('canvas');
          c.width = w;
          c.height = h;
          (c.getContext('2d') as CanvasRenderingContext2D).drawImage(img, 0, 0, w, h);
          c.toDataURL('image/png');
        },
        { s: svg, w, h }
      );
    } finally {
      await fresh.close();
    }
  };
  const ARC =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 500" width="800" height="500"><path d="M300 261 L300 36 A225 225 0 0 1 495 148 Z" fill="#a5a5a5"/><path d="M300 261 L495 148 A225 225 0 0 1 200 460 Z" fill="#ffc000"/></svg>';
  if (VARIANT === 'w16big') await paintAt(WARMBIG, 16, 10);
  if (VARIANT === 'w100') await paintAt(WARMBIG, 100, 62);
  if (VARIANT === 'warc') await paintAt(ARC, 400, 250);
  if (VARIANT === 'warc16') await paintAt(ARC, 16, 10);
  if (VARIANT === 'pwbig') await paintAt(WARMBIG, 800, 500);
  if (VARIANT === 'pwbig3') for (let i = 0; i < 3; i++) await paintAt(WARMBIG, 800, 500);
  if (VARIANT === 'pwhalf') await paintAt(WARMBIG, 400, 250);
  if (VARIANT.startsWith('clip')) {
    await paintAt(TRIVIAL, 800, 500);
    await paintAt(TRIVIAL, 800, 500);
    for (const w of (globalThis as { WARMCLIP?: string[] }).WARMCLIP ?? [])
      await paintAt(w, VARIANT === 'clipstar16' ? 16 : 400, VARIANT === 'clipstar16' ? 10 : 250);
  }
  if (VARIANT === 'pw1') await paintSmall(WARM1);
  if (VARIANT === 'pwall') await paintSmall(WARMALL);
  const paint = async (svg: string): Promise<number[]> => {
    const fresh = await browser.newContext(DPR1 ? { deviceScaleFactor: 1 } : {});
    try {
      return await (
        await fresh.newPage()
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
          canvas.getContext('2d')!.getImageData(0, 0, 1, 1);
          const t25 = performance.now();
          canvas.toDataURL('image/png');
          const t3 = performance.now();
          return [t3 - t0, t1 - t0, t2 - t1, t25 - t2, t3 - t25];
        },
        { svg, w: BOX[0], h: BOX[1] }
      );
    } finally {
      await fresh.close();
    }
  };
  for (const [name, svg] of families) {
    if (VARIANT === 'freshfam' || VARIANT === 'featraw') {
      await browser.close();
      browser = await webkit.launch();
    }
    if (VARIANT === 'warm') await paint(TRIVIAL);
    if (VARIANT === 'gap') await new Promise((r) => setTimeout(r, 1500));
    const rows: string[] = [];
    for (let k = 0; k < 5; k++) rows.push((await paint(svg)).map((x) => Math.round(x)).join('/'));
    console.log(`SEQ ${browserName} ${VARIANT} ${name} ${rows.join(' ')}`);
  }
  if (browser !== fixtureBrowser) await browser.close();
});
