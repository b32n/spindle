import { parseChartXml } from './index';

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const strCache = (vals: string[]): string => `<c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:strCache></c:strRef>`;
const numCache = (vals: (string | null)[]): string => `<c:numRef><c:f>x</c:f><c:numCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache></c:numRef>`;
const ser = (name: string, vals: (string | null)[], opts: { cats?: string[]; fill?: string; ln?: string } = {}): string =>
  `<c:ser><c:tx>${strCache([name])}</c:tx>${opts.fill || opts.ln ? `<c:spPr>${opts.fill ? `<a:solidFill><a:srgbClr val="${opts.fill}"/></a:solidFill>` : ''}${opts.ln ? `<a:ln><a:solidFill><a:srgbClr val="${opts.ln}"/></a:solidFill></a:ln>` : ''}</c:spPr>` : ''}${opts.cats ? `<c:cat>${strCache(opts.cats)}</c:cat>` : ''}<c:val>${numCache(vals)}</c:val></c:ser>`;
const chart = (plot: string, extra = '', title = 'T'): string =>
  `<?xml version="1.0"?><c:chartSpace ${NS}><c:chart>${title ? `<c:title><c:tx><c:rich><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : ''}<c:plotArea>${plot}</c:plotArea>${extra}</c:chart></c:chartSpace>`;

describe('parseChartXml', () => {
  it('reads a column chart', () => {
    const r = parseChartXml(chart(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser('A', ['1', '2.5'], { cats: ['x', 'y'], fill: 'FF0000' })}${ser('B', ['3', null])}</c:barChart>`, '<c:legend/>'));
    expect(r).toEqual({ ok: true, data: { kind: 'column', title: 'T', categories: ['x', 'y'], legend: true, series: [{ name: 'A', color: '#ff0000', values: [1, 2.5] }, { name: 'B', values: [3, null] }] } });
  });
  it('reads bar direction, line colour and pie', () => {
    const bar = parseChartXml(chart(`<c:barChart><c:barDir val="bar"/>${ser('A', ['1'])}</c:barChart>`, '', ''));
    expect(bar.ok && bar.data.kind).toBe('bar');
    expect(bar.ok && bar.data.title).toBeUndefined();
    expect(bar.ok && bar.data.legend).toBe(false);
    const line = parseChartXml(chart(`<c:lineChart><c:grouping val="standard"/>${ser('A', ['1', '2'], { ln: '00ff00', fill: '0000ff' })}</c:lineChart>`));
    expect(line.ok && line.data.series[0].color).toBe('#00ff00');
    const pie = parseChartXml(chart(`<c:pieChart>${ser('A', ['1', '2'], { cats: ['a', 'b'] })}</c:pieChart>`));
    expect(pie.ok && pie.data.kind).toBe('pie');
  });
  it('defaults: column without barDir, series names, category numbering, ragged series', () => {
    const r = parseChartXml(chart(`<c:barChart><c:ser><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser><c:ser><c:cat><c:strLit><c:pt idx="2"><c:v>z</c:v></c:pt></c:strLit></c:cat><c:val>${numCache(['1'])}</c:val></c:ser></c:barChart>`));
    expect(r).toEqual({ ok: true, data: { kind: 'column', title: 'T', categories: ['', '', 'z'], legend: false, series: [{ name: 'Series 1', values: [1, null, null] }, { name: 'Series 2', values: [1, null, null] }] } });
  });
  it('numbers the categories when there are none; mixed and non-numeric values become null', () => {
    const r = parseChartXml(chart(`<c:lineChart>${ser('A', ['1', 'abc', '', '4'])}</c:lineChart>`));
    expect(r.ok && r.data.categories).toEqual(['1', '2', '3', '4']);
    expect(r.ok && r.data.series[0].values).toEqual([1, null, null, 4]);
  });
  it('count falls back to the highest index; bad idx and a series without val are tolerated', () => {
    const r = parseChartXml(chart(`<c:lineChart><c:ser><c:val><c:numRef><c:numCache><c:pt idx="x"><c:v>1</c:v></c:pt><c:pt idx="1"/><c:pt idx="-1"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>${ser('B', ['1', '2'])}<c:ser/></c:lineChart>`));
    expect(r.ok && r.data.series.map((s) => s.values)).toEqual([[null, null], [1, 2], [null, null]]);
  });
  it('reports what it does not draw', () => {
    const reason = (xml: string): string | undefined => {
      const r = parseChartXml(xml);
      return r.ok ? undefined : r.reason;
    };
    expect(reason(chart(`<c:scatterChart>${ser('A', ['1'])}</c:scatterChart>`))).toBe('unsupported-type');
    expect(reason(chart(`<c:areaChart>${ser('A', ['1'])}</c:areaChart>`))).toBe('unsupported-type');
    expect(reason(chart(`<c:bar3DChart>${ser('A', ['1'])}</c:bar3DChart>`))).toBe('unsupported-type');
    expect(reason(chart(`<c:barChart><c:grouping val="stacked"/>${ser('A', ['1'])}</c:barChart>`))).toBe('stacked');
    expect(reason(chart(`<c:barChart><c:grouping val="percentStacked"/>${ser('A', ['1'])}</c:barChart>`))).toBe('stacked');
    expect(reason(chart(`<c:barChart>${ser('A', ['1'])}</c:barChart><c:lineChart>${ser('B', ['1'])}</c:lineChart>`))).toBe('combo');
    expect(reason(chart('<c:barChart/>'))).toBe('empty');
    expect(reason(chart(`<c:barChart><c:ser><c:tx>${strCache(['A'])}</c:tx></c:ser></c:barChart>`))).toBe('empty');
    expect(reason(chart('<c:layout/>'))).toBe('no-chart');
    expect(reason(`<c:chartSpace ${NS}><c:chart/></c:chartSpace>`)).toBe('no-chart');
    expect(reason(`<c:chartSpace ${NS}/>`)).toBe('no-chart');
    expect(reason('not xml <<<')).toBe('malformed');
    expect(reason('')).toBe('malformed');
    expect(reason(`<other ${NS}/>`)).toBe('malformed');
  });
  it('enforces the series and point caps', () => {
    const many = Array.from({ length: 65 }, (_, i) => ser(`S${i}`, ['1'])).join('');
    const r1 = parseChartXml(chart(`<c:barChart>${many}</c:barChart>`));
    expect(r1).toEqual({ ok: false, reason: 'too-large' });
    const huge = `<c:ser><c:val><c:numRef><c:numCache><c:ptCount val="999999999"/></c:numCache></c:numRef></c:val></c:ser>`;
    expect(parseChartXml(chart(`<c:lineChart>${huge}</c:lineChart>`))).toEqual({ ok: false, reason: 'too-large' });
    const cats = `<c:ser><c:cat>${strCache(Array.from({ length: 10 }, () => 'a'))}</c:cat><c:val><c:numRef><c:numCache><c:ptCount val="2"/></c:numCache></c:numRef></c:val></c:ser>`;
    expect(parseChartXml(chart(`<c:lineChart>${cats}</c:lineChart>`)).ok).toBe(true);
    const bigCats = `<c:ser><c:cat><c:strRef><c:strCache><c:ptCount val="1999"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:ptCount val="2"/></c:numCache></c:numRef></c:val></c:ser>`;
    expect(parseChartXml(chart(`<c:lineChart>${bigCats}</c:lineChart>`)).ok).toBe(true);
    const tooManyCats = `<c:ser><c:cat><c:strRef><c:strCache><c:ptCount val="5000"/></c:strCache></c:strRef></c:cat><c:val>${numCache(['1'])}</c:val></c:ser>`;
    expect(parseChartXml(chart(`<c:lineChart>${tooManyCats}</c:lineChart>`))).toEqual({ ok: false, reason: 'too-large' });
  });
  it('does not expand entities and survives a DOCTYPE bomb', () => {
    const bomb = `<?xml version="1.0"?><!DOCTYPE c [<!ENTITY a "AAAA"><!ENTITY b "&a;&a;&a;&a;">]>${chart(`<c:barChart>${ser('&b;', ['1'])}</c:barChart>`).replace('<?xml version="1.0"?>', '')}`;
    const r = parseChartXml(bomb);
    expect(r.ok && r.data.series[0].name).toBe('&b;');
    expect(parseChartXml('<!DOCTYPE x [<!ENTITY a "b">')).toEqual({ ok: false, reason: 'malformed' });
  });
  it('decodes predefined entities in names', () => {
    const r = parseChartXml(chart(`<c:barChart>${ser('A &amp; B &lt;', ['1'])}</c:barChart>`));
    expect(r.ok && r.data.series[0].name).toBe('A & B <');
  });
  it('ignores a non-hex colour', () => {
    const r = parseChartXml(chart(`<c:barChart>${ser('A', ['1'], { fill: 'red' })}</c:barChart>`));
    expect(r.ok && r.data.series[0].color).toBeUndefined();
  });
});
