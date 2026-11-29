import type { OpaquePart } from '@b32nio/spindle-shared/opaque';
import * as shared from '@b32nio/spindle-shared/chart';
import * as io from '@b32nio/spindle-io/chart';
import { clearOpaqueChartCache, opaqueChartDrawing } from './chart';

const part = (xml: string, hash = `sha256-${'a'.repeat(64)}`): OpaquePart => ({ hash, contentType: 'application/xml', bytes: new TextEncoder().encode(xml) });

const CS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const bar = (extra = ''): string =>
  `<c:chartSpace ${CS}><c:chart><c:title><c:tx><c:rich><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/>` +
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Q</c:v></c:tx><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat>` +
  `<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser>${extra}</c:barChart></c:plotArea></c:chart></c:chartSpace>`;
const scatter = `<c:chartSpace ${CS}><c:chart><c:plotArea><c:scatterChart><c:ser/></c:scatterChart></c:plotArea></c:chart></c:chartSpace>`;

describe('opaqueChartDrawing', () => {
  beforeEach(clearOpaqueChartCache);

  it('draws a usable chart part as an svg sized to the frame with the renderer\'s accessible name', () => {
    const d = opaqueChartDrawing(part(bar()), 400.4, 300.6);
    expect(d?.svg).toContain('<svg');
    expect(d?.svg).toContain('viewBox="0 0 400 301"');
    expect(d?.label).toContain('Sales');
    expect(d?.svg).toContain(`aria-label="${d?.label}"`);
  });

  it('answers undefined for a missing part and for a chart it does not draw', () => {
    expect(opaqueChartDrawing(undefined, 100, 100)).toBeUndefined();
    expect(opaqueChartDrawing(part(scatter, `sha256-${'b'.repeat(64)}`), 100, 100)).toBeUndefined();
    expect(opaqueChartDrawing(part('not xml', `sha256-${'c'.repeat(64)}`), 100, 100)).toBeUndefined();
  });

  it('parses a part once per hash and renders once per size', () => {
    const decode = jest.spyOn(TextDecoder.prototype, 'decode');
    const p = part(bar());
    const a = opaqueChartDrawing(p, 200, 100);
    expect(opaqueChartDrawing(p, 200, 100)).toBe(a);
    opaqueChartDrawing(p, 300, 100);
    expect(decode).toHaveBeenCalledTimes(1);
    const miss = part(scatter, `sha256-${'d'.repeat(64)}`);
    opaqueChartDrawing(miss, 10, 10);
    opaqueChartDrawing(miss, 20, 20);
    expect(decode).toHaveBeenCalledTimes(2);
    decode.mockRestore();
  });

  it('keeps its caches bounded', () => {
    const first = part(bar(), `sha256-${'0'.repeat(64)}`);
    const a = opaqueChartDrawing(first, 50, 50);
    for (let i = 1; i <= 260; i++) opaqueChartDrawing(part(bar(), `sha256-${i.toString(16).padStart(64, '0')}`), 50, 50);
    const again = opaqueChartDrawing(first, 50, 50);
    expect(again).not.toBe(a);
    expect(again?.svg).toBe(a?.svg);
  });

  it('escapes markup in the title and series name in the label and the svg', () => {
    const xml = bar().replace('<a:t>Sales</a:t>', `<a:t>R&amp;D &lt;b&gt; "q" 'x'</a:t>`).replace('<c:v>Q</c:v>', `<c:v>S&amp;&lt;"'</c:v>`);
    const d = opaqueChartDrawing(part(xml), 300, 200);
    expect(d?.label).toContain(`R&D <b> "q" 'x'`);
    expect(d?.svg).not.toContain('<b>');
    expect(d?.svg).toContain('R&amp;D &lt;b&gt;');
    expect(d?.svg).toMatch(/aria-label="[^"]*&quot;q&quot;[^"]*"/);
  });

  it('does not parse a part over the size cap, and remembers that', () => {
    const decode = jest.spyOn(TextDecoder.prototype, 'decode');
    const big = part(bar(`<!--${' '.repeat(2 * 1024 * 1024)}-->`), `sha256-${'e'.repeat(64)}`);
    expect(opaqueChartDrawing(big, 100, 100)).toBeUndefined();
    expect(opaqueChartDrawing(big, 120, 100)).toBeUndefined();
    expect(decode).not.toHaveBeenCalled();
    decode.mockRestore();
  });

  it('shares one entry between frames the renderer clamps to the same size', () => {
    const p = part(bar());
    expect(opaqueChartDrawing(p, 1, 2)).toBe(opaqueChartDrawing(p, 40, 79.4));
    expect(opaqueChartDrawing(p, 9000, 100)).toBe(opaqueChartDrawing(p, 99999, 100));
    expect(opaqueChartDrawing(p, 9000, 100)?.svg).toContain('viewBox="0 0 8192 100"');
  });

  it('falls back to the placeholder (undefined) when the parser or the renderer throws, and remembers a parse failure', () => {
    const parse = jest.spyOn(io, 'parseChartXml').mockImplementation(() => {
      throw new Error('boom');
    });
    const p = part(bar(), `sha256-${'f'.repeat(64)}`);
    expect(opaqueChartDrawing(p, 100, 100)).toBeUndefined();
    expect(opaqueChartDrawing(p, 100, 100)).toBeUndefined();
    expect(parse).toHaveBeenCalledTimes(1);
    parse.mockRestore();
    const render = jest.spyOn(shared, 'renderChartSvg').mockImplementation(() => {
      throw new Error('boom');
    });
    expect(opaqueChartDrawing(part(bar(), `sha256-${'7'.repeat(64)}`), 100, 100)).toBeUndefined();
    render.mockRestore();
  });
});
