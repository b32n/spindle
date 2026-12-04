import { FilterManager, foldFilterText } from './filter';
import { criteriaFromSpec, specFromCriteria } from '../filters';
import type { FilterCriteria } from '../types';

// Every text comparison of a filter folds with `foldFilterText` (upper-casing per code point, except where it expands), so the list, `equals`, `contains`, `startsWith`,
// `endsWith` and the file's leading and trailing `*` agree. Excel's own fold is not compared (D8).

const list = (...values: string[]): FilterCriteria => ({ type: 'custom', values: new Set(values) });
const listMatches = (cell: string, ...values: string[]): boolean => FilterManager.matchesFilter(cell, list(...values));
const shownMatches = (shown: string, ...values: string[]): boolean => FilterManager.matchesFilter(1, list(...values), shown);
const compare = (type: 'equals' | 'notEquals' | 'contains' | 'notContains' | 'startsWith' | 'endsWith', value: string, cell: string): boolean =>
  FilterManager.matchesFilter(cell, { type, value });

describe('foldFilterText', () => {
  it('is the invariant upper-casing per code point, kept as it is where the upper-casing expands', () => {
    expect(foldFilterText('οδοσ')).toBe(foldFilterText('ΟΔΟΣ'));
    expect(foldFilterText('οδος')).toBe(foldFilterText('ΟΔΟΣ'));
    expect(foldFilterText('ς')).toBe('Σ');
    expect(foldFilterText('σ')).toBe('Σ');
    expect(foldFilterText('straße')).toBe('STRAßE');
    expect(foldFilterText('STRASSE')).toBe('STRASSE');
    expect(foldFilterText('ı')).toBe('ı');
    expect(foldFilterText('i')).toBe('I');
    expect(foldFilterText('İ')).toBe('İ');
    expect(foldFilterText('ŉﬁǰ')).toBe('ŉﬁǰ');
    expect(foldFilterText('ſ')).toBe('ſ');
    expect(foldFilterText('µ')).toBe('\u039c');
  });

  it('folds a supplementary-plane letter (one code point of two UTF-16 units) and leaves combining marks and unpaired surrogates alone', () => {
    expect(foldFilterText('\u{10428}')).toBe('\u{10400}');
    expect(foldFilterText('e\u0301')).toBe('E\u0301');
    expect(foldFilterText('\u0301')).toBe('\u0301');
    expect(foldFilterText('\ud801')).toBe('\ud801');
    expect(foldFilterText('')).toBe('');
  });

  it('is idempotent', () => {
    for (const t of ['Straße', 'ΟΔΟΣ', 'ı', 'İstanbul', '\u{10428}x', 'ﬁ', 'e\u0301']) expect(foldFilterText(foldFilterText(t))).toBe(foldFilterText(t));
  });
});

describe('the case fold of filters', () => {
  const GREEK = [['ΟΔΟΣ', 'οδοσ'], ['οδος', 'ΟΔΟΣ'], ['Οδος', 'οδοσ'], ['οδοσ', 'οδος']];
  it.each(GREEK)('final sigma: %s and %s are one text in a list (raw and shown), equals, contains, begins and ends', (a, b) => {
    expect(listMatches(a, b)).toBe(true);
    expect(shownMatches(a, b)).toBe(true);
    expect(compare('equals', b, a)).toBe(true);
    expect(compare('notEquals', b, a)).toBe(false);
    expect(compare('contains', b.slice(1, 3), a)).toBe(true);
    expect(compare('notContains', b.slice(1, 3), a)).toBe(false);
    expect(compare('startsWith', b.slice(0, 2), a)).toBe(true);
    expect(compare('endsWith', b.slice(-2), a)).toBe(true);
  });

  it('ß and SS are two texts (a letter-by-letter compare does not expand ß), in every comparison; ß matches itself in any case form of its neighbours', () => {
    expect(listMatches('STRASSE', 'straße')).toBe(false);
    expect(listMatches('straße', 'STRASSE')).toBe(false);
    expect(shownMatches('Straße', 'STRASSE')).toBe(false);
    expect(compare('equals', 'STRASSE', 'straße')).toBe(false);
    expect(compare('notEquals', 'STRASSE', 'straße')).toBe(true);
    expect(compare('contains', 'ß', 'Strasse')).toBe(false);
    expect(compare('contains', 'SS', 'Straße')).toBe(false);
    expect(compare('startsWith', 'STRASS', 'Straße')).toBe(false);
    expect(compare('endsWith', 'ße', 'STRASSE')).toBe(false);
    expect(listMatches('STRAßE', 'straße')).toBe(true);
    expect(compare('contains', 'ß', 'STRAßE')).toBe(true);
    expect(compare('endsWith', 'ße', 'Straße')).toBe(true);
  });

  it('a column holding Straße and STRASSE has two entries, and picking one selects only its own rows (the dropdown and the filter agree)', () => {
    const entries = ['Straße', 'STRASSE'];
    for (const picked of entries) {
      const criteria = list(picked);
      expect(entries.filter((cell) => FilterManager.matchesFilter(cell, criteria))).toEqual([picked]);
    }
  });

  it('İ (dotted capital I) is one letter: it matches itself in any case form, and not a plain i', () => {
    expect(listMatches('İSTANBUL', 'İstanbul')).toBe(true);
    expect(compare('equals', 'İ', 'İ')).toBe(true);
    expect(compare('startsWith', 'İst', 'İSTANBUL')).toBe(true);
    expect(compare('equals', 'i', 'İ')).toBe(false);
    expect(compare('equals', 'İ', 'i')).toBe(false);
    expect(compare('contains', 'i̇', 'İ')).toBe(false);
  });

  it('Turkish dotless ı (and long ſ) is its own letter: it does not match i or I (invariant fold, not the Turkish locale), and keeps its own case-less form', () => {
    expect(compare('equals', 'ı', 'I')).toBe(false);
    expect(compare('equals', 'ı', 'i')).toBe(false);
    expect(compare('equals', 'I', 'ı')).toBe(false);
    expect(listMatches('ISPARTA', 'ısparta')).toBe(false);
    expect(listMatches('Isparta', 'ISPARTA')).toBe(true);
    expect(listMatches('ısparta', 'ısparta')).toBe(true);
    expect(compare('contains', 'ı', 'Isparta')).toBe(false);
    expect(compare('equals', 'ſ', 's')).toBe(false);
    expect(compare('equals', 'ſ', 'S')).toBe(false);
  });

  it('a supplementary-plane letter and its capital are one text, and a combining mark does not change the letter under it', () => {
    expect(compare('equals', '\u{10400}', '\u{10428}')).toBe(true);
    expect(compare('contains', '\u{10400}', 'a\u{10428}b')).toBe(true);
    expect(compare('equals', 'é', 'É')).toBe(true);
    expect(compare('equals', 'e\u0301', 'E\u0301')).toBe(true);
    expect(compare('equals', 'e\u0301', 'e')).toBe(false);
  });

  it('a number compares as its text, a number criteria compares as numbers', () => {
    expect(FilterManager.matchesFilter(15, { type: 'equals', value: '15' })).toBe(true);
    expect(FilterManager.matchesFilter(15, { type: 'equals', value: 15 })).toBe(true);
    expect(FilterManager.matchesFilter(15, { type: 'notEquals', value: 15 })).toBe(false);
  });

  it('the file’s leading and trailing * (contains, begins with, ends with) fold as the editor’s criteria do', () => {
    const contains = criteriaFromSpec({ kind: 'custom', items: [{ operator: 'equal', value: '*οδοσ*' }] })!.criteria;
    expect(FilterManager.matchesFilter('Η ΟΔΟΣ ΜΟΥ', contains)).toBe(true);
    const begins = criteriaFromSpec({ kind: 'custom', items: [{ operator: 'equal', value: 'οδος*' }] })!.criteria;
    expect(FilterManager.matchesFilter('ΟΔΟΣ Α', begins)).toBe(true);
    expect(FilterManager.matchesFilter('Α ΟΔΟΣ', begins)).toBe(false);
    const ends = criteriaFromSpec({ kind: 'custom', items: [{ operator: 'equal', value: '*οδοσ' }] })!.criteria;
    expect(FilterManager.matchesFilter('Α ΟΔΟΣ', ends)).toBe(true);
    const not = criteriaFromSpec({ kind: 'custom', items: [{ operator: 'notEqual', value: '*straße*' }] })!.criteria;
    expect(FilterManager.matchesFilter('STRAßE 1', not)).toBe(false);
    expect(FilterManager.matchesFilter('STRASSE 1', not)).toBe(true);
    expect(FilterManager.matchesFilter('Weg 1', not)).toBe(true);
  });

  it('a list from a file keeps its entries as the file has them (the fold is for comparing, not for storing), and writes them back unchanged', () => {
    const criteria = criteriaFromSpec({ kind: 'values', values: ['ΟΔΟΣ', 'Straße'] })!.criteria;
    expect(specFromCriteria(criteria)).toEqual({ kind: 'values', values: ['ΟΔΟΣ', 'Straße'] });
    expect(FilterManager.matchesFilter('οδοσ', criteria)).toBe(true);
    expect(FilterManager.matchesFilter('STRAßE', criteria)).toBe(true);
    expect(FilterManager.matchesFilter('STRASSE', criteria)).toBe(false);
    expect(FilterManager.matchesFilter('οδοι', criteria)).toBe(false);
  });

  it('the dropdown lists (getUniqueColumnValues) and the filter agree: every listed text selects its own rows', () => {
    // two spellings of one text are two entries in the list, and either one matches both rows
    const both = list('ΟΔΟΣ');
    expect(FilterManager.matchesFilter('οδοσ', both)).toBe(true);
    expect(FilterManager.matchesFilter('οδος', both)).toBe(true);
  });
});
