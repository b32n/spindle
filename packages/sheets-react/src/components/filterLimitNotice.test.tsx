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

  it('stays in the page, empty and not shown, when there is no notice (so a screen reader hears the text appear)', () => {
    const out = renderToStaticMarkup(<FilterLimitNotice text={undefined} />);
    expect(out).toContain('role="status"');
    expect(out).toContain('display:none');
  });
});
