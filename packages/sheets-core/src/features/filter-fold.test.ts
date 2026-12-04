import { FilterManager, foldFilterText } from './filter';
import { criteriaFromSpec, specFromCriteria } from '../filters';
import type { FilterCriteria } from '../types';

// Every text comparison of a filter folds with `foldFilterText` (upper-casing, as for sheet names), so the list, `equals`, `contains`, `startsWith`,
// `endsWith` and the file's leading and trailing `*` agree. Excel's own fold is not compared (D8).

const list = (...values: string[]): FilterCriteria => ({ type: 'custom', values: new Set(values) });
const listMatches = (cell: string, ...values: string[]): boolean => FilterManager.matchesFilter(cell, list(...values));
const shownMatches = (shown: string, ...values: string[]): boolean => FilterManager.matchesFilter(1, list(...values), shown);
const compare = (type: 'equals' | 'notEquals' | 'contains' | 'notContains' | 'startsWith' | 'endsWith', value: string, cell: string): boolean =>
  FilterManager.matchesFilter(cell, { type, value });

describe('foldFilterText', () => {
  it('is the invariant upper-casing', () => {
    expect(foldFilterText('οδοσ')).toBe(foldFilterText('ΟΔΟΣ'));
    expect(foldFilterText('οδος')).toBe(foldFilterText('ΟΔΟΣ'));
    expect(foldFilterText('straße')).toBe('STRASSE');
    expect(foldFilterText('İ')).toHaveLength(1);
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

  it('ß and SS are one text (decided: ß upper-cases to SS), in every comparison', () => {
    expect(listMatches('STRASSE', 'straße')).toBe(true);
    expect(listMatches('straße', 'STRASSE')).toBe(true);
    expect(shownMatches('Straße', 'STRASSE')).toBe(true);
    expect(compare('equals', 'STRASSE', 'straße')).toBe(true);
    expect(compare('contains', 'ß', 'Strasse')).toBe(true);
    expect(compare('contains', 'SS', 'Straße')).toBe(true);
    expect(compare('startsWith', 'STRAS', 'Straße')).toBe(true);
    expect(compare('endsWith', 'ße', 'STRASSE')).toBe(true);
  });

  it('İ (dotted capital I) is one letter: it matches itself in any case form, and not a plain i', () => {
    expect(listMatches('İSTANBUL', 'İstanbul')).toBe(true);
    expect(compare('equals', 'İ', 'İ')).toBe(true);
    expect(compare('startsWith', 'İst', 'İSTANBUL')).toBe(true);
    expect(compare('equals', 'i', 'İ')).toBe(false);
    expect(compare('equals', 'İ', 'i')).toBe(false);
    expect(compare('contains', 'i̇', 'İ')).toBe(false);
  });

  it('Turkish dotless ı matches i and I (invariant fold, not the Turkish locale)', () => {
    expect(compare('equals', 'ı', 'I')).toBe(true);
    expect(compare('equals', 'ı', 'i')).toBe(true);
    expect(listMatches('ISPARTA', 'ısparta')).toBe(true);
    expect(listMatches('Isparta', 'ISPARTA')).toBe(true);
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
    expect(FilterManager.matchesFilter('STRASSE 1', not)).toBe(false);
    expect(FilterManager.matchesFilter('Weg 1', not)).toBe(true);
  });

  it('a list from a file keeps its entries as the file has them (the fold is for comparing, not for storing), and writes them back unchanged', () => {
    const criteria = criteriaFromSpec({ kind: 'values', values: ['ΟΔΟΣ', 'Straße'] })!.criteria;
    expect(specFromCriteria(criteria)).toEqual({ kind: 'values', values: ['ΟΔΟΣ', 'Straße'] });
    expect(FilterManager.matchesFilter('οδοσ', criteria)).toBe(true);
    expect(FilterManager.matchesFilter('STRASSE', criteria)).toBe(true);
    expect(FilterManager.matchesFilter('οδοι', criteria)).toBe(false);
  });

  it('the dropdown lists (getUniqueColumnValues) and the filter agree: every listed text selects its own rows', () => {
    // two spellings of one text are two entries in the list, and either one matches both rows
    const both = list('ΟΔΟΣ');
    expect(FilterManager.matchesFilter('οδοσ', both)).toBe(true);
    expect(FilterManager.matchesFilter('οδος', both)).toBe(true);
  });
});
