import type { SheetObject } from '@b32nio/spindle-sheets-core';

// Defence in depth (X11c): whatever the drawing of a chart is, it is checked like any picture's SVG before it is shown. Here the renderer is made to give a drawing that is not purely graphical (a script), which
// the allow-list refuses: the chart is kept and shown as a placeholder that says so, and nothing is cached as a picture.
jest.mock('@b32nio/spindle-sheets-core', () => {
  const actual = jest.requireActual('@b32nio/spindle-sheets-core');
  return { ...actual, chartImageOf: (...args: unknown[]) => ({ ...actual.chartImageOf(...args), svg: '<svg xmlns="http://www.w3.org/2000/svg"><script>window.__ran = true;</script></svg>' }) };
});

import { chartSourceOf, clearChartReads, drawBudget, ImageCache } from './objectImages';
import { drawnAs } from './objectLayout';
import { rasterSize } from './svgRaster';

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const COLUMN = new TextEncoder().encode(`<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`);
const object: SheetObject = { id: 'c', kind: 'chart', anchor: { type: 'twoCell' }, partRefs: [{ name: 'xl/charts/chart1.xml', hash: 'a'.repeat(64) }], drawing: 'd', spans: {}, alt: 'Sales' };

beforeEach(() => clearChartReads());

describe('a chart whose drawing the allow-list refuses', () => {
  it('is not a picture source: it is unsafe, never a data URL', () => {
    expect(chartSourceOf('a'.repeat(64), COLUMN, 480, 320)).toEqual({ why: 'unsafe' });
  });

  it('is a placeholder with its own label, and it is not drawn', () => {
    const d = drawnAs(object, () => COLUMN, new ImageCache(), drawBudget(), rasterSize(480, 320, 1000, 600), { w: 480, h: 320 });
    expect(d).toEqual({ type: 'box', label: 'Chart (kept, not drawn: its drawing is more than the editor paints)', alt: 'Sales' });
  });
});
