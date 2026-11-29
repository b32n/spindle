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
    expect(r).toEqual({ ok: true, data: { kind: 'column', title: 'T', categories: ['', '', 'z'], legend: false, series: [{ name: 'Series1', values: [1, null, null] }, { name: 'Series2', values: [1, null, null] }] } });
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
  it('rejects a hostile category count without allocating it', () => {
    const hostile = `<c:ser><c:cat><c:strRef><c:strCache><c:ptCount val="999999999"/><c:pt idx="0"><c:v>a</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val>${numCache(['1'])}</c:val></c:ser>`;
    expect(parseChartXml(chart(`<c:barChart>${hostile}</c:barChart>`))).toEqual({ ok: false, reason: 'too-large' });
  });
  it('refuses a log or reversed value axis and reads fixed bounds', () => {
    const body = `<c:barChart>${ser('S', ['1', '2'])}</c:barChart>`;
    const withAx = (scaling: string): string => chart(`${body}<c:valAx><c:scaling>${scaling}</c:scaling></c:valAx>`);
    expect(parseChartXml(withAx('<c:logBase val="10"/>'))).toEqual({ ok: false, reason: 'value-axis' });
    expect(parseChartXml(withAx('<c:orientation val="maxMin"/>'))).toEqual({ ok: false, reason: 'value-axis' });
    const r = parseChartXml(withAx('<c:orientation val="minMax"/><c:max val="10"/><c:min val="-2.5"/>'));
    expect(r.ok && [r.data.valueMin, r.data.valueMax]).toEqual([-2.5, 10]);
    const bad = parseChartXml(withAx('<c:max val="abc"/><c:min val="1e200"/>'));
    expect(bad.ok && 'valueMin' in bad.data).toBe(false);
    expect(bad.ok && 'valueMax' in bad.data).toBe(false);
  });
  it('shows numeric category serials as labels (known limitation)', () => {
    const r = parseChartXml(chart(`<c:barChart><c:ser><c:cat><c:numRef><c:numCache><c:formatCode>m/d/yyyy</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>43831</c:v></c:pt></c:numCache></c:numRef></c:cat><c:val>${numCache(['1'])}</c:val></c:ser></c:barChart>`));
    expect(r.ok && r.data.categories).toEqual(['43831']);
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
  it('reads a multi-level category cache (innermost level)', () => {
    const multi = '<c:cat><c:multiLvlStrRef><c:f>x</c:f><c:multiLvlStrCache><c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>a</c:v></c:pt><c:pt idx="1"><c:v>b</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>G</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>';
    const r = parseChartXml(chart(`<c:barChart><c:ser>${multi}<c:val>${numCache(['1', '2'])}</c:val></c:ser></c:barChart>`));
    expect(r.ok && r.data.categories).toEqual(['a', 'b']);
    const flat = parseChartXml(chart(`<c:barChart><c:ser><c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="1"/><c:pt idx="0"><c:v>q</c:v></c:pt></c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val>${numCache(['1'])}</c:val></c:ser></c:barChart>`));
    expect(flat.ok && flat.data.categories).toEqual(['q']);
  });
  it('titles: cell-linked, multi-paragraph, and absent', () => {
    const withTitle = (inner: string): string => `<?xml version="1.0"?><c:chartSpace ${NS}><c:chart><c:title>${inner}</c:title><c:plotArea><c:barChart>${ser('A', ['1'])}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const title = (inner: string): string | undefined => {
      const r = parseChartXml(withTitle(inner));
      return r.ok ? r.data.title : 'FAIL';
    };
    expect(title(`<c:tx>${strCache(['Linked'])}</c:tx>`)).toBe('Linked');
    expect(title('<c:tx><c:rich><a:p><a:r><a:t>One</a:t></a:r></a:p><a:p><a:r><a:t>Two</a:t></a:r></a:p></c:rich></c:tx>')).toBe('One Two');
    expect(title('<c:overlay val="0"/>')).toBe('A'); // automatic title: the single series' name
    expect(title('<c:tx><c:rich><a:p/></c:rich></c:tx>')).toBeUndefined();
  });
  it('an automatic title needs exactly one named series', () => {
    const two = parseChartXml(`<?xml version="1.0"?><c:chartSpace ${NS}><c:chart><c:title/><c:plotArea><c:barChart>${ser('A', ['1'])}${ser('B', ['1'])}</c:barChart></c:plotArea></c:chart></c:chartSpace>`);
    expect(two.ok && two.data.title).toBeUndefined();
    const none = parseChartXml(`<?xml version="1.0"?><c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart>${ser('A', ['1'])}</c:barChart></c:plotArea></c:chart></c:chartSpace>`);
    expect(none.ok && none.data.title).toBeUndefined();
  });
  it('reads dispBlanksAs for lines: span and zero are kept, gap and other kinds are not', () => {
    const blanks = (kind: string, v: string): unknown => {
      const r = parseChartXml(chart(`<c:${kind}>${ser('A', ['1'])}</c:${kind}>`, `<c:dispBlanksAs val="${v}"/>`));
      return r.ok ? r.data.blanksAs : 'FAIL';
    };
    expect(blanks('lineChart', 'span')).toBe('span');
    expect(blanks('lineChart', 'zero')).toBe('zero');
    expect(blanks('lineChart', 'gap')).toBeUndefined();
    expect(blanks('lineChart', 'bogus')).toBeUndefined();
    expect(blanks('barChart', 'zero')).toBeUndefined();
  });
  it('a series name given as c:tx/c:v', () => {
    const r = parseChartXml(chart(`<c:barChart><c:ser><c:tx><c:v> Literal </c:v></c:tx><c:val>${numCache(['1'])}</c:val></c:ser><c:ser><c:tx><c:v/></c:tx><c:val>${numCache(['1'])}</c:val></c:ser></c:barChart>`));
    expect(r.ok && r.data.series.map((x) => x.name)).toEqual(['Literal', 'Series2']);
  });
  it('a multi-series pie is reported, a one-series pie is drawn', () => {
    expect(parseChartXml(chart(`<c:pieChart>${ser('A', ['1'])}${ser('B', ['2'])}</c:pieChart>`))).toEqual({ ok: false, reason: 'multi-series-pie' });
    expect(parseChartXml(chart(`<c:pieChart>${ser('A', ['1'])}</c:pieChart>`)).ok).toBe(true);
  });
  it('strips characters XML cannot carry from names, categories and the title', () => {
    const r = parseChartXml(chart(`<c:barChart>${ser('n&#1;m', ['1'], { cats: ['c&#2;d'] })}</c:barChart>`, '', 'ti&#3;tle'));
    expect(r.ok && r.data.series[0].name).toBe('nm');
    expect(r.ok && r.data.categories).toEqual(['cd']);
    expect(r.ok && r.data.title).toBe('title');
  });
  it('only decimal notation is a number', () => {
    const r = parseChartXml(chart(`<c:lineChart>${ser('A', ['0x10', '1_0', '0b11', '0o7', 'Infinity', '1e400', '1e2', '-.5', '+3', '4.', ' 7 '])}</c:lineChart>`));
    expect(r.ok && r.data.series[0].values).toEqual([null, null, null, null, null, null, 100, -0.5, 3, 4, 7]);
  });
  it('reads a reversed category axis', () => {
    const plot = (orientation: string): string => `<c:barChart><c:barDir val="bar"/>${ser('A', ['1'])}</c:barChart><c:catAx><c:scaling><c:orientation val="${orientation}"/></c:scaling></c:catAx>`;
    const rev = parseChartXml(chart(plot('maxMin')));
    expect(rev.ok && rev.data.reverseCategories).toBe(true);
    const fwd = parseChartXml(chart(plot('minMax')));
    expect(fwd.ok && 'reverseCategories' in fwd.data).toBe(false);
  });
  it('orders series by c:order (stable, unordered ones last)', () => {
    const o = (name: string, order: string | null): string => ser(name, ['1']).replace('<c:ser>', `<c:ser>${order === null ? '' : `<c:order val="${order}"/>`}`);
    const r = parseChartXml(chart(`<c:barChart>${o('B', '1')}${o('A', '0')}${o('N', null)}${o('M', 'x')}${o('C', '1')}</c:barChart>`));
    expect(r.ok && r.data.series.map((s) => s.name)).toEqual(['A', 'B', 'C', 'N', 'M']);
  });
  it('ignores a point whose idx is empty or not a plain integer', () => {
    const pt = (idx: string, v: string): string => `<c:pt idx="${idx}"><c:v>${v}</c:v></c:pt>`;
    const r = parseChartXml(chart(`<c:lineChart><c:ser><c:val><c:numLit><c:ptCount val="2"/>${pt('', '9')}${pt(' 1', '8')}${pt('1.5', '7')}${pt('1', '5')}<c:pt><c:v>4</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart>`));
    expect(r.ok && r.data.series[0].values).toEqual([null, 5]);
  });
  it('rejects a hostile long digit run in linear time', () => {
    const t0 = Date.now();
    const r = parseChartXml(chart(`<c:lineChart>${ser('A', ['1'.repeat(100000) + 'x', '1'.repeat(100000) + '.' + '2'.repeat(10) + 'e5'])}</c:lineChart>`));
    expect(r.ok && r.data.series[0].values).toEqual([null, null]);
    expect(Date.now() - t0).toBeLessThan(2000);
  });
});
