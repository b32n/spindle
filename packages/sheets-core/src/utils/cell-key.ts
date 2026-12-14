// Cell key utilities.
//
// Two key formats coexist:
//   - Index keys ("r:c", numeric)   — used in events and on the wire (consumer-facing payloads)
//   - Stable keys ("rowId:colId")   — used internally by Sheet storage and FormulaGraph,
//                                     where collab safety requires identifiers that
//                                     don't shift under concurrent inserts.
//
// Translate at boundaries using SheetImpl's row/col order maps.

export function getCellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function parseCellKey(key: string): { row: number; col: number } {
  const [row, col] = key.split(':').map(Number);
  return { row, col };
}

/** The most digits a part may have for the digit loop to be exact (a number of 15 digits is below 2^53). */
const MAX_EXACT_DIGITS = 15;

/**
 * `parseCellKey` for the open of a million cells: the row and the column of an "r:c" key are written to `out`, and nothing is allocated (no
 * split, no array, no `Number` of a substring) for the keys a file has, `\d+:\d+` with at most 15 digits a part. Every other key (an empty part,
 * a sign, a letter, an exponent, a space, `0x`, a third part, more digits than a number holds exactly) is parsed as the open did before: the first
 * two parts of the split, each by `Number`, so a missing or unreadable part is `NaN` and a key such as '1e3:2' or ' 1:2' gives what `Number` gives.
 */
export function parseCellKeyInto(key: string, out: { row: number; col: number }): void {
  const n = key.length;
  let i = 0;
  let row = 0;
  for (; i < n; i++) {
    const d = key.charCodeAt(i) - 48;
    if (d < 0 || d > 9) break;
    row = row * 10 + d;
  }
  if (i > 0 && i <= MAX_EXACT_DIGITS && i < n && key.charCodeAt(i) === 58) {
    const start = ++i;
    let col = 0;
    for (; i < n; i++) {
      const d = key.charCodeAt(i) - 48;
      if (d < 0 || d > 9) break;
      col = col * 10 + d;
    }
    if (i === n && i > start && i - start <= MAX_EXACT_DIGITS) {
      out.row = row;
      out.col = col;
      return;
    }
  }
  const [rowText, colText] = key.split(':');
  out.row = Number(rowText);
  out.col = Number(colText);
}

export function isValidCellKey(key: string): boolean {
  const parts = key.split(':');
  if (parts.length !== 2) return false;
  const row = Number(parts[0]);
  const col = Number(parts[1]);
  return !isNaN(row) && !isNaN(col) && row >= 0 && col >= 0;
}

/** Build a stable cell key from row/column IDs. */
export function getStableCellKey(rowId: string, colId: string): string {
  return `${rowId}:${colId}`;
}

/** Parse a stable cell key back into its row/column ID parts. */
export function parseStableCellKey(key: string): { rowId: string; colId: string } {
  const sep = key.indexOf(':');
  return { rowId: key.slice(0, sep), colId: key.slice(sep + 1) };
}
