import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createOpaqueElement, type OpaqueElement } from '@b32nio/spindle-slides-core';
import { OpaqueView } from './elements/OpaqueView';

const el = (extra: Partial<OpaqueElement> = {}): OpaqueElement => ({ ...createOpaqueElement({ containerId: 's', index: 'a', kind: 'chart', partRefs: [] }), ...extra });
const html = (e: OpaqueElement): string => renderToStaticMarkup(<OpaqueView el={e} />);

describe('OpaqueView', () => {
  it('draws a labelled placeholder with the chart title and says what the element is for assistive technology', () => {
    const h = html(el({ title: 'Sales 2024' }));
    expect(h).toContain('Chart: Sales 2024 (kept, not editable)');
    expect(h).toContain('role="img"');
    expect(h).toContain('aria-label="Chart: Sales 2024 (kept, not editable)"');
    expect(h).toContain('data-opaque-kind="chart"');
    expect(h).not.toContain('<img');
  });

  it('adds the source\'s alternative text to the accessible name, and shows a poster behind the label', () => {
    const h = html(el({ kind: 'media', props: { clip: 'videoFile' }, alt: 'Intro clip', poster: 'data:image/png;base64,AA==' }));
    expect(h).toContain('aria-label="Video (kept, not editable). Intro clip"');
    expect(h).toContain('<img src="data:image/png;base64,AA==" alt=""');
    expect(h).toContain('>Video (kept, not editable)<');
  });
});

describe('OpaqueView drawing a cached chart', () => {
  const CS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
  const xml =
    `<c:chartSpace ${CS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Q</c:v></c:tx>` +
    `<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>` +
    `<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const part = { hash: `sha256-${'e'.repeat(64)}`, contentType: 'application/xml', bytes: new TextEncoder().encode(xml) };
  const chart = (extra: Partial<OpaqueElement> = {}): OpaqueElement => el({ w: 320, h: 200, ...extra });

  it('draws an svg in the frame instead of the placeholder, still an image with its kind', () => {
    const h = renderToStaticMarkup(<OpaqueView el={chart()} part={part} />);
    expect(h).toContain('<svg');
    expect(h).toContain('viewBox="0 0 320 200"');
    expect(h).toContain('aria-label="column chart, 1 series (Q), 1 categories"');
    expect(h.match(/role="img"/g)).toHaveLength(1); // the svg alone names the chart
    expect(h).toContain('data-opaque-kind="chart"');
    expect(h).toContain('data-opaque-note="Chart (kept, not editable)"');
    expect(h).not.toContain('dashed');
  });

  it('carries the alternative text as hidden text next to the svg, not as a second image name', () => {
    const h = renderToStaticMarkup(<OpaqueView el={chart({ alt: 'Revenue' })} part={part} />);
    expect(h).toMatch(/<\/div><span[^>]*>Chart \(kept, not editable\)\. Revenue<\/span>/);
    expect(h.match(/role="img"/g)).toHaveLength(1);
  });

  it('announces "kept, not editable" to assistive technology through hidden text, with or without alt text', () => {
    expect(renderToStaticMarkup(<OpaqueView el={chart()} part={part} />)).toMatch(/<\/div><span[^>]*>Chart \(kept, not editable\)<\/span>/);
  });

  it('keeps the placeholder without a part, for a part that is not drawable and for other kinds', () => {
    expect(html(chart())).toContain('>Chart (kept, not editable)<');
    expect(renderToStaticMarkup(<OpaqueView el={chart()} part={{ ...part, hash: `sha256-${'f'.repeat(64)}`, bytes: new TextEncoder().encode('<x/>') }} />)).toContain('>Chart (kept, not editable)<');
    expect(renderToStaticMarkup(<OpaqueView el={chart({ kind: 'smartArt' })} part={part} />)).not.toContain('<svg');
  });
});
