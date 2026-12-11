import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { findAll, mockHooks, reset, settle, textOf, type MiniElement } from './miniReact';
import { createOpeningStore } from '../importProgress';

jest.mock('react', () => {
  const actual = jest.requireActual('react');
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const merged = { ...actual, ...require('./miniReact').mockHooks };
  return { __esModule: true, ...merged, default: merged };
});

import { ImportProgressPanel, OpeningView } from './ImportProgressPanel';

void mockHooks;
afterEach(() => reset());

describe('OpeningView', () => {
  const noop = (): void => undefined;

  it('is a polite status that stays in the page, empty and visually hidden (clipped, not display:none), while nothing opens', () => {
    const out = renderToStaticMarkup(<OpeningView state={undefined} onCancel={noop} onDismiss={noop} />);
    expect(out).toContain('role="status"');
    expect(out).toContain('aria-live="polite"');
    expect(out).toContain('aria-busy="false"');
    expect(out).toContain('data-testid="import-progress"');
    expect(out).toContain('clip:rect(0 0 0 0)');
    expect(out).not.toContain('display:none');
    expect(out).not.toContain('<button');
  });

  it('shows the words and a Cancel button while a file is read', () => {
    const out = renderToStaticMarkup(<OpeningView state={{ phase: 'reading', fileName: 'big.xlsx', cells: 1500 }} onCancel={noop} onDismiss={noop} />);
    expect(out).toContain('aria-busy="true"');
    expect(out).toContain('Opening big.xlsx: 1,500 cells read');
    expect(out).toContain('data-testid="import-progress-cancel"');
    expect(out).toMatch(/<button[^>]*type="button"[^>]*>Cancel<\/button>/);
    expect(out).not.toContain('clip:rect');
  });

  it('keeps Cancel while the workbook is built (the build is cut into slices and stops between two, the workbook as it was), and says how far it is', () => {
    const out = renderToStaticMarkup(<OpeningView state={{ phase: 'building', fileName: 'big.xlsx', cells: 5 }} onCancel={noop} onDismiss={noop} />);
    expect(out).toContain('Building the workbook from big.xlsx…');
    expect(out).toContain('data-testid="import-progress-cancel"');
    expect(renderToStaticMarkup(<OpeningView state={{ phase: 'building', fileName: 'big.xlsx', cells: 5, percent: 41 }} onCancel={noop} onDismiss={noop} />)).toContain('Building the workbook from big.xlsx: 41%');
  });

  it('says it was cancelled, with a Dismiss button, and is no longer busy', () => {
    const out = renderToStaticMarkup(<OpeningView state={{ phase: 'cancelled', fileName: 'big.xlsx', cells: 0 }} onCancel={noop} onDismiss={noop} />);
    expect(out).toContain('aria-busy="false"');
    expect(out).toContain('was cancelled');
    expect(out).toContain('data-testid="import-progress-dismiss"');
    expect(out).toMatch(/>Dismiss<\/button>/);
  });
});

describe('ImportProgressPanel', () => {
  const byId = (tree: unknown, id: string): MiniElement | undefined => findAll(tree, (el) => el.props['data-testid'] === id)[0];

  it('follows its store: hidden, then the words with Cancel (which calls onCancel), then Dismiss after a cancel (which clears the store)', () => {
    const store = createOpeningStore();
    let cancels = 0;
    const root = <ImportProgressPanel store={store} onCancel={() => cancels++} />;
    expect(byId(settle(root), 'import-progress-cancel')).toBeUndefined();
    store.set({ phase: 'reading', fileName: 'a.xlsx', cells: 3 });
    let tree = settle(root);
    expect(textOf(byId(tree, 'import-progress-text'))).toBe('Opening a.xlsx: 3 cells read');
    (byId(tree, 'import-progress-cancel')?.props.onClick as () => void)();
    expect(cancels).toBe(1);
    store.set({ phase: 'cancelled', fileName: 'a.xlsx', cells: 0 });
    tree = settle(root);
    (byId(tree, 'import-progress-dismiss')?.props.onClick as () => void)();
    expect(store.get()).toBeUndefined();
    expect(cancels).toBe(1);
  });

  it('renders on the server too (the snapshot is the store as it is)', () => {
    const store = createOpeningStore();
    store.set({ phase: 'checking', fileName: 'a.xlsx', cells: 0 });
    expect(renderToStaticMarkup(<ImportProgressPanel store={store} onCancel={() => undefined} />)).toContain('Checking a.xlsx…');
  });
});
