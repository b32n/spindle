import type { OpaquePart } from '@b32nio/spindle-shared/opaque';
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
});
