import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import type { CellHyperlink } from '@b32nio/spindle-sheets-core';
import { LinkBar } from './LinkBar';
import { findAll, textOf, type MiniElement } from './miniReact';

// Rendered to static markup (the same technique as sheetTabs.test.tsx); the click is checked on the element tree, since there is no DOM to click.
const html = (link: CellHyperlink, message = ''): string => renderToStaticMarkup(<LinkBar link={link} message={message} onFollow={() => {}} />);

describe('LinkBar (static markup)', () => {
  it('is a labelled group with the target text', () => {
    const out = html('https://example.com/page');
    expect(out).toContain('role="group"');
    expect(out).toContain('aria-label="Link of the selected cell"');
    expect(out).toContain('>https://example.com/page</span>');
  });

  it('shows the tooltip text and the button is described by it', () => {
    const out = html({ url: 'https://example.com', tooltip: 'Open the docs' });
    expect(out).toContain('id="link-bar-tooltip"');
    expect(out).toContain('>Open the docs</span>');
    expect(out).toMatch(/<button[^>]*aria-describedby="link-bar-tooltip"/);
  });

  it('has no tooltip element and no aria-describedby when there is no tooltip', () => {
    const out = html('https://example.com');
    expect(out).not.toContain('link-bar-tooltip');
    expect(out).not.toContain('aria-describedby');
  });

  it('names the button for an address and for a place, with Open or Go as its text', () => {
    const ext = html('https://example.com');
    expect(ext).toMatch(/<button[^>]*aria-label="Open https:\/\/example.com"[^>]*>Open<\/button>/);
    const internal = html({ location: 'Sheet2!A1' });
    expect(internal).toMatch(/<button[^>]*aria-label="Go to Sheet2!A1"[^>]*>Go<\/button>/);
    expect(html({ url: 'mailto:a@b.c' })).toMatch(/>Open<\/button>/);
  });

  it('renders the message in a polite status region (empty when there is none)', () => {
    expect(html('https://example.com', 'The sheet is hidden.')).toMatch(/<span[^>]*role="status"[^>]*aria-live="polite"[^>]*>The sheet is hidden\.<\/span>/);
    expect(html('https://example.com')).toMatch(/role="status"[^>]*><\/span>/);
  });

  it('escapes hostile text in the target and the message', () => {
    const out = html({ location: '<img src=x onerror=alert(1)>' }, '<b>x</b>');
    expect(out).not.toContain('<img');
    expect(out).not.toContain('<b>');
  });

  it('the follow button calls onFollow when clicked', () => {
    let followed = 0;
    // (memo() wraps the component function in an object: `.type` is the function, called here for its element tree)
    const tree = (LinkBar as unknown as { type: (p: unknown) => unknown }).type({ link: 'https://example.com', message: 'm', onFollow: () => followed++ });
    const button = findAll(tree, (el: MiniElement) => el.type === 'button')[0];
    expect(textOf(button)).toBe('Open');
    (button.props.onClick as () => void)();
    expect(followed).toBe(1);
  });
});
