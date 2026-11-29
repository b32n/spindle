import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createOpaqueElement, type OpaqueElement } from '@b32nio/spindle-slides-core';

const xml =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:pieChart><c:ser><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>';
const part = { hash: `sha256-${'9'.repeat(64)}`, contentType: 'application/xml', bytes: new TextEncoder().encode(xml) };
let current: OpaqueElement | undefined;

jest.mock('../hooks', () => ({ useElement: () => current, useTheme: () => ({}) }));
jest.mock('../context/DeckContext', () => ({
  useDeckContext: () => ({ deck: { getOpaquePart: (h: string) => (h === part.hash ? part : undefined) }, nodes: { register: jest.fn(), unregister: jest.fn() }, transient: {} }),
}));

import { ElementView } from './elements/ElementView';

const base = createOpaqueElement({ containerId: 's', index: 'a', kind: 'chart', partRefs: [], w: 100, h: 80 } as never);
const draw = (): string => renderToStaticMarkup(<ElementView elementId="x" />);

describe('ElementView drawing a chart from the deck\'s opaque store', () => {
  it('looks the root chart part up in the deck and draws it', () => {
    current = { ...base, partRefs: [{ hash: `sha256-${'0'.repeat(64)}`, role: 'workbook' }, { hash: part.hash, role: 'chart' }] };
    expect(draw()).toContain('<svg');
  });

  it('keeps the placeholder for a chart without a chart-role part, a part the deck lacks, and other kinds', () => {
    current = { ...base, partRefs: [{ hash: part.hash, role: 'workbook' }] };
    expect(draw()).toContain('Chart (kept, not editable)');
    current = { ...base, partRefs: [{ hash: `sha256-${'1'.repeat(64)}`, role: 'chart' }] };
    expect(draw()).not.toContain('<svg');
    current = { ...base, kind: 'ole', partRefs: [{ hash: part.hash, role: 'chart' }] };
    expect(draw()).not.toContain('<svg');
  });

  it('renders nothing for a missing element', () => {
    current = undefined;
    expect(draw()).toBe('');
  });
});
