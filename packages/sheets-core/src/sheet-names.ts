// Sheet names are unique without regard to case (Excel): the model refuses a clash on rename and repairs one on add and on load.

/**
 * The names taken so far. `claim` gives a name back unchanged when no sheet has it (any case), else `name (2)`, `name (3)`, ... the
 * first free one (the importer's rule), and remembers it. The next number per name is kept, so claiming many alike names is linear.
 */
export class SheetNames {
  private readonly taken = new Set<string>();
  private readonly next = new Map<string, number>();

  constructor(names: Iterable<string> = []) {
    for (const name of names) this.taken.add(name.toLowerCase());
  }

  claim(name: string): string {
    const key = name.toLowerCase();
    let candidate = name;
    if (this.taken.has(key)) {
      let n = this.next.get(key) ?? 2;
      do candidate = `${name} (${n++})`;
      while (this.taken.has(candidate.toLowerCase()));
      this.next.set(key, n);
    }
    this.taken.add(candidate.toLowerCase());
    return candidate;
  }
}

/** The first `SheetN` (N from 1) that none of `names` has, counting every sheet: hidden and very hidden ones too. */
export function nextDefaultSheetName(names: Iterable<string>): string {
  const keys = new Set<string>();
  for (const name of names) keys.add(name.toLowerCase());
  let n = 1;
  while (keys.has(`sheet${n}`)) n++;
  return `Sheet${n}`;
}
