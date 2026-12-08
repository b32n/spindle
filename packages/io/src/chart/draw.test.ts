import { chartImageOf, chartPaintWeight, CHART_DEFAULT_SIZE, MAX_CHART_PART_BYTES, readChartPart } from './index';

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

describe('chartPaintWeight', () => {
  it('is the weight of the SVG the chart is drawn as, at the extent the file gives or the default', () => {
    const w = chartPaintWeight(column);
    expect(w).toBeGreaterThan(0);
    expect(chartPaintWeight(column, { cx: CHART_DEFAULT_SIZE.width * 9525, cy: CHART_DEFAULT_SIZE.height * 9525 })).toBe(w);
    expect(chartPaintWeight(column, { cx: 800 * 9525, cy: 600 * 9525 })).toBeGreaterThan(0);
  });

  it('is undefined for a chart that is not drawn', () => {
    expect(chartPaintWeight(bytes('x'))).toBeUndefined();
    // (an SVG over the byte cap of the sniffer is not one the editor draws)
    expect(chartPaintWeight(column, undefined, 10)).toBeUndefined();
    expect(chartPaintWeight(chart(`<c:areaChart>${ser('A', [1], ['x'])}</c:areaChart>`))).toBeUndefined();
  });

  it('a chart whose labels are any text is drawn the same: they are not in the SVG', () => {
    const plain = chartPaintWeight(chart(`<c:barChart>${ser('A', [1, 2], ['a', 'b'])}</c:barChart>`));
    const accents = chartPaintWeight(chart(`<c:barChart>${ser('Ä', [1, 2], ['é', '日本'])}</c:barChart>`, undefined, 'Umsätze €'));
    expect(accents).toBe(plain);
  });
});
