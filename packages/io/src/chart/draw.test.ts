import * as chartModule from './index';
import { admitChartParts, isChartPartType, chartBoxOf, chartImageOf, chartOver, chartPaintWeight, chartReadStats, clearChartMemo, CHART_DEFAULT_SIZE, MAX_CHART_MEMO, MAX_CHART_PART_BYTES, readChartMemo, readChartPart } from './index';

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const bytes = (s: string): Uint8Array => new TextEncoder().encode(s);
const ser = (name: string, vals: number[], cats: string[]): string =>
  `<c:ser><c:tx><c:v>${name}</c:v></c:tx><c:cat><c:strLit><c:ptCount val="${cats.length}"/>${cats.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:strLit></c:cat><c:val><c:numLit><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`;
const chart = (plot: string, head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', title = 'Sales'): Uint8Array =>
  bytes(`${head}<c:chartSpace ${NS}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>${plot}</c:plotArea><c:legend/></c:chart></c:chartSpace>`);
const column = chart(`<c:barChart><c:barDir val="col"/>${ser('North', [3, 5, 4], ['Jan', 'Feb', 'Mar'])}${ser('South', [2, 6, 1], ['Jan', 'Feb', 'Mar'])}</c:barChart>`);

describe('readChartPart', () => {
  it('reads a chart part by its cached values', () => {
    const r = readChartPart(column);
    expect(r.ok && r.data).toMatchObject({ kind: 'column', title: 'Sales', categories: ['Jan', 'Feb', 'Mar'] });
  });

  it('reads UTF-16 and a byte order mark as the importer does', () => {
    const text = new TextDecoder().decode(column);
    const utf16 = new Uint8Array([0xff, 0xfe, ...new Uint8Array(Uint16Array.from(Array.from(text, (c) => c.charCodeAt(0))).buffer)]);
    expect(readChartPart(utf16).ok).toBe(true);
    expect(readChartPart(new Uint8Array([0xef, 0xbb, 0xbf, ...column])).ok).toBe(true);
  });

  it('refuses a part over the size a host reads, and S15\'s unsafe markup: a document type, an entity, a processing instruction, a declaration that is not the grammar\'s', () => {
    expect(readChartPart(new Uint8Array(MAX_CHART_PART_BYTES + 1))).toEqual({ ok: false, reason: 'part-size' });
    const reason = (head: string): string | undefined => {
      const r = readChartPart(chart('<c:barChart/>', head));
      return r.ok ? undefined : r.reason;
    };
    expect(reason('<!DOCTYPE c [<!ENTITY a "b">]>')).toBe('unsafe');
    expect(reason('<?xml version="1.0"?><!ENTITY a "b">')).toBe('unsafe');
    expect(reason('<?xml version="1.0"?><?pi x?>')).toBe('unsafe');
    expect(reason('<?xml version=1.0?>')).toBe('unsafe');
    expect(reason('<?xml version="1.0" encoding="UTF-7"?>')).toBe('unsafe');
    expect(reason('')).toBe('empty');
  });

  it('says why a chart is not drawn (the reader\'s own reasons come through)', () => {
    expect(readChartPart(chart(`<c:scatterChart>${ser('A', [1], ['x'])}</c:scatterChart>`))).toEqual({ ok: false, reason: 'unsupported-type' });
    expect(readChartPart(bytes('not xml'))).toEqual({ ok: false, reason: 'malformed' });
  });
});

describe('chartImageOf', () => {
  it('draws the geometry as an SVG with no text and gives the text as positioned labels, and the accessible name', () => {
    const r = readChartPart(column);
    const d = chartImageOf((r.ok && r.data) as never, 400, 250);
    expect(d.svg).toMatch(/^<svg [^>]*width="400" height="250"/);
    expect(d.svg).not.toMatch(/<text|aria-label|role=/);
    expect([d.width, d.height]).toEqual([400, 250]);
    expect(d.labels.map((l) => l.text)).toEqual(expect.arrayContaining(['Sales', 'Jan', 'North', 'South']));
    expect(d.label).toBe('Sales: column chart, 2 series (North, South), 3 categories');
  });
});

const weightOf = (part: Uint8Array, size?: { cx: number; cy: number }, svgBytes?: number): number | undefined => {
  const read = readChartPart(part);
  return read.ok ? chartPaintWeight(read.data, size, svgBytes) : undefined;
};

describe('chartPaintWeight', () => {
  it('is the weight of the SVG the chart is drawn as, at the extent the file gives or the default', () => {
    const w = weightOf(column);
    expect(w).toBeGreaterThan(0);
    expect(weightOf(column, { cx: CHART_DEFAULT_SIZE.width * 9525, cy: CHART_DEFAULT_SIZE.height * 9525 })).toBe(w);
    expect(weightOf(column, { cx: 800 * 9525, cy: 600 * 9525 })).toBeGreaterThan(0);
  });

  it('is undefined for a chart that is not drawn', () => {
    expect(weightOf(bytes('x'))).toBeUndefined();
    // (an SVG over the byte cap of the sniffer is not one the editor draws)
    expect(weightOf(column, undefined, 10)).toBeUndefined();
    expect(weightOf(chart(`<c:areaChart>${ser('A', [1], ['x'])}</c:areaChart>`))).toBeUndefined();
  });

  it('a chart whose labels are any text is drawn the same: they are not in the SVG', () => {
    const plain = weightOf(chart(`<c:barChart>${ser('A', [1, 2], ['a', 'b'])}</c:barChart>`));
    const accents = weightOf(chart(`<c:barChart>${ser('Ä', [1, 2], ['é', '日本'])}</c:barChart>`, undefined, 'Umsätze €'));
    expect(accents).toBe(plain);
  });
});

describe('the chart reads of one workbook (admitChartParts)', () => {
  const part = (hash: string, size = 10): { hash: string; size: number } => ({ hash, size });

  it('admits the first parts by content hash (code units, ascending) that fit, whatever the order they are given in', () => {
    const parts = ['d', 'B', 'a', 'c', 'A'].map((h) => part(h));
    expect([...admitChartParts(parts, { parts: 3, bytes: 1000 })]).toEqual(['A', 'B', 'a']);
    expect([...admitChartParts([...parts].reverse(), { parts: 3, bytes: 1000 })]).toEqual(['A', 'B', 'a']);
  });

  it('counts a hash once however many parts hold it, and spends the byte budget: a part that does not fit is left out and a smaller later one may still be read', () => {
    expect([...admitChartParts([part('a', 600), part('a', 600), part('b', 600), part('c', 300)], { parts: 10, bytes: 1000 })]).toEqual(['a', 'c']);
  });

  it('gives no share to a part over what a chart is read at, and defaults to 64 parts and 8 MiB', () => {
    expect([...admitChartParts([part('a', MAX_CHART_PART_BYTES + 1), part('b')])]).toEqual(['b']);
    expect(admitChartParts(Array.from({ length: 100 }, (_, i) => part(`h${String(i).padStart(3, '0')}`))).size).toBe(64);
    expect(admitChartParts(Array.from({ length: 10 }, (_, i) => part(`h${i}`, MAX_CHART_PART_BYTES))).size).toBe(4);
  });
});

describe('readChartMemo (a part is parsed once for its content hash, for every path)', () => {
  beforeEach(() => clearChartMemo());

  it('parses once however many times it is asked, counts the bytes parsed, and gives the same answer', () => {
    const first = readChartMemo('h1', column);
    for (let i = 0; i < 5; i++) expect(readChartMemo('h1', column)).toBe(first);
    expect(chartReadStats).toEqual({ parses: 1, bytes: column.byteLength });
    readChartMemo('h2', column);
    expect(chartReadStats.parses).toBe(2);
  });

  it('keeps at most MAX_CHART_MEMO parts, the least recently used going first', () => {
    for (let i = 0; i < MAX_CHART_MEMO; i++) readChartMemo(`h${i}`, column);
    readChartMemo('h0', column); // h0 is the most recent now, h1 the oldest
    readChartMemo('new', column);
    expect(chartReadStats.parses).toBe(MAX_CHART_MEMO + 1);
    readChartMemo('h0', column);
    expect(chartReadStats.parses).toBe(MAX_CHART_MEMO + 1);
    readChartMemo('h1', column);
    expect(chartReadStats.parses).toBe(MAX_CHART_MEMO + 2);
  });

  it('refuses a part over the size without parsing it twice, and clearing starts the counts again', () => {
    const big = new Uint8Array(MAX_CHART_PART_BYTES + 1);
    expect(readChartMemo('big', big)).toEqual({ ok: false, reason: 'part-size' });
    clearChartMemo();
    expect(chartReadStats).toEqual({ parses: 0, bytes: 0 });
  });
});

describe('chartOver (why a chart the reader could draw is a placeholder: the one answer of import and export)', () => {
  beforeEach(() => clearChartMemo());
  const heavy = chart(`<c:barChart><c:barDir val="col"/>${Array.from({ length: 4 }, (_, k) => ser(`S${k}`, Array.from({ length: 100 }, (_, i) => (i * 7 + k) % 23), Array.from({ length: 100 }, (_, i) => `c${i}`))).join('')}</c:barChart>`);
  const many = chart(`<c:barChart>${Array.from({ length: 65 }, (_, k) => ser(`S${k}`, [1], ['a'])).join('')}</c:barChart>`);
  const all = new Set(['column', 'heavy', 'many', 'scatter']);

  it('is undefined for a chart that is drawn, one that is not drawn for another reason (a type, a part over the size) and a hash the budget has', () => {
    expect(chartOver('column', column, undefined, all)).toBeUndefined();
    expect(chartOver('scatter', chart(`<c:scatterChart>${ser('A', [1], ['x'])}</c:scatterChart>`), undefined, all)).toBeUndefined();
    expect(chartOver('big', new Uint8Array(MAX_CHART_PART_BYTES + 1), undefined, new Set())).toBeUndefined();
  });

  it('says budget for a part the workbook does not read (and does not parse it), cap for more series than the reader draws, paint for a drawing over the paint budget at the extent the file gives', () => {
    expect(chartOver('column', column, undefined, new Set())).toEqual({ reason: 'budget' });
    expect(chartReadStats.parses).toBe(0);
    expect(chartOver('many', many, undefined, all)).toEqual({ reason: 'cap' });
    const over = chartOver('heavy', heavy, { cx: 1200 * 9525, cy: 800 * 9525 }, all);
    expect(over).toMatchObject({ reason: 'paint', weight: expect.any(Number) });
    expect(chartOver('column', column, { cx: 1200 * 9525, cy: 800 * 9525 }, all)).toBeUndefined();
  });

  it('says cap for a pie of more slices than a sheet draws, whatever its weight (a pie of 2,000 slices has none: the allow-list refuses it), and is silent for one of 12', () => {
    const pie = (n: number): Uint8Array => chart(`<c:pieChart>${ser('S', Array.from({ length: n }, (_, i) => i + 1), Array.from({ length: n }, (_, i) => `c${i}`))}</c:pieChart>`);
    expect([chartOver('p12', pie(12), undefined, new Set(['p12'])), chartOver('p13', pie(13), undefined, new Set(['p13'])), chartOver('p13', pie(13), { cx: 100 * 9525, cy: 100 * 9525 }, new Set(['p13']))]).toEqual([undefined, { reason: 'cap' }, { reason: 'cap' }]);
    const huge = chart(`<c:pieChart>${ser('S', [1], ['a']).replace(/ptCount val="1"/g, 'ptCount val="1999"')}</c:pieChart>`);
    expect(chartOver('huge', huge, undefined, new Set(['huge']))).toEqual({ reason: 'cap' });
  });

  it('decides a chart whose box is not given at the largest bitmap the editor paints (0.4 MP): a part of weight between 150 and 240 is over there, and under in a box of a quarter of a megapixel or less', () => {
    const points = Array.from({ length: 60 }, (_, i) => i);
    const line = chart(`<c:lineChart>${ser('A', points, points.map(String))}${ser('B', points, points.map(String))}</c:lineChart>`);
    const read = readChartPart(line);
    const weight = read.ok ? (chartPaintWeight(read.data) as number) : 0;
    expect([weight > 150, weight < 240]).toEqual([true, true]);
    const px = (w: number, h: number): { cx: number; cy: number } => ({ cx: w * 9525, cy: h * 9525 });
    expect(chartOver('line', line, undefined, new Set(['line']))).toEqual({ reason: 'paint', weight, worstBox: true });
    expect(chartOver('line', line, px(480, 320), new Set(['line']))).toBeUndefined();
    expect(chartOver('line', line, px(500, 500), new Set(['line']))).toBeUndefined();
    expect(chartOver('line', line, px(800, 500), new Set(['line']))).toEqual({ reason: 'paint', weight });
    expect(chartOver('line', line, px(2000, 2000), new Set(['line']))).toEqual({ reason: 'paint', weight });
  });

  it('takes the extent of a one-cell or absolute anchor as the box and none from a two-cell anchor', () => {
    const size = { cx: 9525, cy: 9525 };
    expect([chartBoxOf('oneCell', size), chartBoxOf('absolute', size), chartBoxOf('twoCell', size), chartBoxOf('oneCell', undefined)]).toEqual([size, size, undefined, undefined]);
  });

  it('weighs a part once for each size when given the cache', () => {
    const weights = new Map<string, number | undefined>();
    chartOver('heavy', heavy, undefined, all, weights);
    chartOver('heavy', heavy, undefined, all, weights);
    expect([...weights.keys()]).toEqual(['heavy|x']);
    expect(chartReadStats.parses).toBe(1);
  });
});

describe('the exports of @b32nio/spindle-io/chart', () => {
  it('names the readers, the drawers, the budget and the memo, each a value that is there', () => {
    const names = ['parseChartXml', 'readChartPart', 'chartImageOf', 'chartPaintWeight', 'readChartMemo', 'clearChartMemo', 'chartReadStats', 'chartOver', 'chartBoxOf', 'admitChartParts', 'isChartPartType', 'MAX_CHART_PART_BYTES', 'CHART_DEFAULT_SIZE', 'MAX_CHART_READ_PARTS', 'MAX_CHART_READ_BYTES', 'MAX_CHART_MEMO', 'DEFAULT_CHART_READ_LIMITS'];
    for (const n of names) expect([n, (chartModule as Record<string, unknown>)[n] !== undefined]).toEqual([n, true]);
    expect(Object.keys(chartModule).sort()).toEqual([...names].sort());
  });
});

describe('isChartPartType', () => {
  it('is the chart part content type only: not chartex, not application/xml, not a missing type', () => {
    expect(isChartPartType('application/vnd.openxmlformats-officedocument.drawingml.chart+xml')).toBe(true);
    expect(isChartPartType('application/vnd.ms-office.chartex+xml')).toBe(false);
    expect(isChartPartType('application/xml')).toBe(false);
    expect(isChartPartType(undefined)).toBe(false);
  });
});
