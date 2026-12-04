import type { SpreadsheetFilterCriteria } from './export/xlsx/types';

// ---------------------------------------------------------------------------
// What the editor can evaluate of the criteria of a file's filter column (S10), in one place for the import (the editor's `ColumnFilter`
// is made from it), the export (and back) and the loss detector (which reports the rest as `xlsx.autoFilter`):
//   - a list of values (`filters`, with `blank`), with no date groups: the editor's multi-select;
//   - one comparison: equal and not equal to a text or number, with a leading and/or trailing `*` (contains, begins with, ends with), and
//     the ordered comparisons against a number;
//   - two comparisons joined by `and` that are `>= a` and `<= b`: between.
// Everything else (top 10, colour, icon, dynamic date rules, date groups, other wildcards, an `or` of two) is kept as it was read and its
// rows stay as the file hid them.
// ---------------------------------------------------------------------------

export interface WildcardPattern {
  kind: 'equals' | 'contains' | 'startsWith' | 'endsWith';
  /** The text with the `~` escapes removed. */
  text: string;
}

/**
 * A filter text read as Excel does: `*` is any run, `?` any one character, `~` takes the next character literally. Only the forms with
 * no wildcard (equals) and a leading and/or trailing `*` (ends with, begins with, contains) are patterns the editor has; any other
 * (a `?`, a `*` inside, a lone `*`, a trailing `~`) is `undefined`.
 */
export function parseWildcard(value: string): WildcardPattern | undefined {
  let text = '';
  let leading = false;
  let trailing = false;
  for (let i = 0; i < value.length; i++) {
    const c = value[i];
    if (c === '~') {
      if (i + 1 >= value.length) return undefined;
      text += value[++i];
    } else if (c === '*') {
      if (i === 0) leading = true;
      else if (i === value.length - 1) trailing = true;
      else return undefined;
    } else if (c === '?') return undefined;
    else text += c;
  }
  if (text === '' && (leading || trailing)) return undefined;
  if (leading && trailing) return { kind: 'contains', text };
  if (leading) return { kind: 'endsWith', text };
  if (trailing) return { kind: 'startsWith', text };
  return { kind: 'equals', text };
}

/** `text` as a filter value that matches it literally (the wildcard characters and `~` escaped). */
export const escapeWildcard = (text: string): string => text.replace(/[~*?]/g, '~$&');

/** A comparison value as a finite number, or `undefined` when it is not one (empty or blank text is not a number). */
export function filterNumber(value: string): number | undefined {
  const t = value.trim();
  if (t === '' || t.length > 64) return undefined;
  const n = Number(t);
  return Number.isFinite(n) ? n : undefined;
}

/** Whether the editor can evaluate the criteria (see above); the others are kept as extras. */
export function isEvaluableCriteria(spec: SpreadsheetFilterCriteria): boolean {
  if (spec.kind === 'values') return spec.dateGroups === undefined || spec.dateGroups.length === 0;
  if (spec.kind !== 'custom') return false;
  const [a, b] = spec.items;
  if (b === undefined) {
    if (a === undefined) return false;
    if (a.operator === 'equal') return parseWildcard(a.value) !== undefined;
    if (a.operator === 'notEqual') {
      const p = parseWildcard(a.value);
      return p !== undefined && (p.kind === 'equals' || p.kind === 'contains');
    }
    return filterNumber(a.value) !== undefined;
  }
  if (spec.and !== true || spec.items.length !== 2) return false;
  const ops = [a.operator, b.operator].sort().join();
  return ops === 'greaterThanOrEqual,lessThanOrEqual' && filterNumber(a.value) !== undefined && filterNumber(b.value) !== undefined;
}
