// Sheet names are unique without regard to case (Excel): the model refuses a clash on rename and repairs one on add and on load.

import { foldSheetName, withSuffix } from '@b32nio/spindle-shared';

// The rules are shared with the reader and the writer (`@b32nio/spindle-shared`, `sheet-names.ts`); the model's own bookkeeping of the names is here.
export { foldSheetName, withSuffix, SHEET_NAME_MAX } from '@b32nio/spindle-shared';

/**
 * The names taken so far. `claim` gives a name back unchanged when no sheet has it (any case), else `name (2)`, `name (3)`, ... the
 * first free one (the importer's rule; the name is cut to leave room for the suffix within 31 characters), and remembers it. The next
 * number per name is kept, so claiming many alike names is linear.
 */
export class SheetNames {
  private readonly taken = new Set<string>();
  private readonly next = new Map<string, number>();

  constructor(names: Iterable<string> = []) {
    for (const name of names) this.taken.add(foldSheetName(name));
  }

  claim(name: string): string {
    const key = foldSheetName(name);
    let candidate = name;
    if (this.taken.has(key)) {
      let n = this.next.get(key) ?? 2;
      do candidate = withSuffix(name, ` (${n++})`);
      while (this.taken.has(foldSheetName(candidate)));
      this.next.set(key, n);
    }
    this.taken.add(foldSheetName(candidate));
    return candidate;
  }
}

/** The names sheets are shown with, for the names as typed in the order of the sheets: the first keeps its name, a later one a name an earlier one has gets a suffix. */
export function effectiveSheetNames(typed: Iterable<string>): string[] {
  const claimed = new SheetNames();
  return Array.from(typed, (name) => claimed.claim(name));
}

/** The first `SheetN` (N from 1) that none of `names` has, counting every sheet: hidden and very hidden ones too. */
export function nextDefaultSheetName(names: Iterable<string>): string {
  const keys = new Set<string>();
  for (const name of names) keys.add(foldSheetName(name));
  let n = 1;
  while (keys.has(`SHEET${n}`)) n++;
  return `Sheet${n}`;
}
