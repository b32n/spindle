import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DV_TYPE_AHEAD_MS, DV_VISIBLE_OPTIONS } from './dvDropdown';

// The figures of the dropdown that documentation/sheets/data-validation.md quotes are the code's.
const doc = readFileSync(join(__dirname, '../../../../documentation/sheets/data-validation.md'), 'utf8');

describe('the dropdown as the document describes it', () => {
  it('shows a window of eight options and ends a type-ahead after 800 milliseconds', () => {
    expect(DV_VISIBLE_OPTIONS).toBe(8);
    expect(DV_TYPE_AHEAD_MS).toBe(800);
    expect(doc).toContain('a window of eight options (`DV_VISIBLE_OPTIONS`)');
    expect(doc).toContain('a pause of 800 milliseconds (`DV_TYPE_AHEAD_MS`)');
  });
});
