import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createOpaqueElement, type OpaqueElement } from '@b32nio/spindle-slides-core';

const xml =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:pieChart><c:ser><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>';
const part = { hash: `sha256-${'9'.repeat(64)}`, contentType: 'application/xml', bytes: new TextEncoder().encode(xml) };
let current: OpaqueElement | undefined;
let stored = true;
let deckOn: jest.Mock = jest.fn();

jest.mock('../hooks', () => ({ useElement: () => current, useTheme: () => ({}) }));
jest.mock('../context/DeckContext', () => ({
  useDeckContext: () => ({ deck: { getOpaquePart: (h: string) => (h === part.hash && stored ? part : undefined), on: (...a: unknown[]) => deckOn(...a) }, nodes: { register: jest.fn(), unregister: jest.fn() }, transient: {} }),
}));

import { ElementView, subscribeOpaqueParts } from './elements/ElementView';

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

  it('draws the chart once its part has arrived (the part, not the element, is what the view reads)', () => {
    current = { ...base, partRefs: [{ hash: part.hash, role: 'chart' }] };
    stored = false;
    expect(draw()).toContain('Chart (kept, not editable)');
    stored = true;
    expect(draw()).toContain('<svg');
  });

  it('subscribes to part changes for a chart only, not for other opaque kinds', () => {
    const on = jest.fn();
    deckOn = on;
    // The server renderer never subscribes, so run the subscription the way a client render would.
    const spy = jest.spyOn(React, 'useSyncExternalStore').mockImplementation((subscribe, read) => (subscribe(() => undefined), read()));
    current = { ...base, partRefs: [{ hash: part.hash, role: 'chart' }] };
    draw();
    expect(on).toHaveBeenCalled();
    on.mockClear();
    current = { ...base, kind: 'smartArt', partRefs: [] };
    draw();
    expect(on).not.toHaveBeenCalled();
    spy.mockRestore();
  });

  it('renders nothing for a missing element', () => {
    current = undefined;
    expect(draw()).toBe('');
  });
});

describe('subscribeOpaqueParts', () => {
  const fake = () => {
    let handler: (e: { type: string; payload: unknown }) => void = () => undefined;
    const off = jest.fn();
    const deck = { on: jest.fn((_t: string, h: typeof handler) => ((handler = h), off)) };
    return { deck: deck as never, off, emit: (payload: unknown) => handler({ type: 'deckChange', payload }) };
  };

  it('notifies on opaque-part and whole-deck changes only, and unsubscribes', () => {
    const { deck, off, emit } = fake();
    const cb = jest.fn();
    const stop = subscribeOpaqueParts(deck, cb);
    emit({ keys: ['title'] });
    emit(undefined);
    emit({});
    expect(cb).not.toHaveBeenCalled();
    emit({ keys: ['opaqueParts'] });
    emit({ keys: ['*'] });
    expect(cb).toHaveBeenCalledTimes(2);
    stop();
    expect(off).toHaveBeenCalled();
  });

  it('is a no-op without a deck', () => {
    expect(subscribeOpaqueParts(undefined, jest.fn())()).toBeUndefined();
  });
});
