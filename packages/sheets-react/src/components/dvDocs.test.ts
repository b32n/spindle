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

describe('a typed time as the document describes it', () => {
  it('says every cell takes it, and that a text length rule counts the number stored', () => {
    expect(doc).toContain('every cell takes a typed time, not only the cells of a rule');
    expect(doc).toContain('a `textLength` rule counts the characters of the number stored, as it does for a typed date (a typed `10:00` is `0.4166666666666667`, 18 characters, not the five of the text');
  });
});
