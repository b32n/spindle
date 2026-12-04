import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { FilterLimitNotice } from './FilterLimitNotice';

describe('FilterLimitNotice', () => {
  it('is a polite status with the text when a filter has more rows than the editor checks', () => {
    const out = renderToStaticMarkup(<FilterLimitNotice text="The filter checks 10 of 12 rows." />);
    expect(out).toMatch(/role="status"/);
    expect(out).toMatch(/aria-live="polite"/);
    expect(out).toContain('data-testid="filter-limit-notice"');
    expect(out).toContain('>The filter checks 10 of 12 rows.</div>');
    expect(out).not.toContain('display:none');
  });

  it('stays in the page, empty and visually hidden (clipped to a pixel, not display:none), when there is no notice, so a screen reader hears the text appear', () => {
    const out = renderToStaticMarkup(<FilterLimitNotice text={undefined} />);
    expect(out).toContain('role="status"');
    expect(out).toContain('aria-live="polite"');
    expect(out).toContain('data-testid="filter-limit-notice"');
    expect(out).toMatch(/><\/div>$/);
    expect(out).not.toContain('display:none');
    expect(out).not.toContain('visibility:hidden');
    expect(out).toContain('width:1px');
    expect(out).toContain('height:1px');
    expect(out).toContain('clip:rect(0 0 0 0)');
  });

  it('is the same element (tag, role, live region, test id) with and without a notice: only its text and look change', () => {
    const shape = (text: string | undefined): string => renderToStaticMarkup(<FilterLimitNotice text={text} />).replace(/ style="[^"]*"/, '').replace(/>[^<]*<\/div>$/, '></div>');
    expect(shape('The filter checks 1 of 2 rows.')).toBe(shape(undefined));
    const shown = renderToStaticMarkup(<FilterLimitNotice text="x" />);
    expect(shown).toContain('background:#fef3c7');
    expect(shown).not.toContain('clip:rect');
  });
});
