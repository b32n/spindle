import type { SpreadsheetCell, SpreadsheetLink } from '@b32nio/spindle-shared/export/xlsx';
import { countCover, lastCover, sweepCover, type CellIndex } from './cell-ranges';
import { MAX_COL, type RangeBounds } from './cell-ref';

// ---------------------------------------------------------------------------
// The cells of one sheet handed on while the sheet is read (L10-B). The reader of a sheet that has a `CellStream` does not keep a map of its cells: each cell kept is put in a chunk
// of `chunkCells`, and a full chunk goes to the stream, which may make the reader wait (`chunk` may return a promise: back-pressure). What the sheet's own map would have done to the
// cells afterwards is told to the stream as patches over the cells it has been given, each named by its ordinal, its place among the cells kept (the order of the map):
//   - a cell reference that comes again replaces the cell that has the reference (the map keeps the first place and the last value): `replace`
//   - the cells a merge covers but its first are dropped: `drop`
//   - the cells a hyperlink covers are given the link: `link`
// A cell not sent yet (the last, partial chunk) is changed where it is, so a sheet of fewer cells than a chunk is sent as it is and needs no patch.
// What is held for a sheet is the row and column of each cell (6 bytes), the cells of the chunk being filled, and, once cells come out of order or twice, a map from
// each position to its ordinal.
// ---------------------------------------------------------------------------

/** A change to cells that were sent already. */
export type CellPatch =
  | { kind: 'replace'; entries: Array<[ordinal: number, cell: SpreadsheetCell]> }
  | { kind: 'drop'; ordinals: number[] }
  /** `values[i]` is the link of the cell `ordinals[i]` (a value may be listed for many cells: each cell is given a copy of its own). */
  | { kind: 'link'; ordinals: number[]; values: Array<string | SpreadsheetLink> };

/** Where the cells of one sheet go. */
export interface CellStream {
  /** Cells in a chunk (at least 1). */
  readonly chunkCells: number;
  /** A chunk of the sheet's cells, in order; the reader waits for the promise it returns. */
  chunk(entries: Array<[string, SpreadsheetCell]>): void | Promise<void>;
  /** Changes to cells sent in chunks before. */
  patch(patch: CellPatch): void | Promise<void>;
  /** The sheet is read to its end: it has `cells` cells. */
  end(cells: number): void;
}

/**
 * Whether the cells of a sheet whose part has this text can be built into a model as they come, with nothing said about them after the last one that changes which cells there are or what the model makes of
 * them: no merge (the cells it covers go), no filter (the model reads the file's cells by position), no array formula (the cells under its range go, and the cells it covers are read by position), and no
 * character reference (`&#97;rray`: the attribute says `array` without the text having it). A name is found as a piece of text anywhere in the part, so a part that only mentions one (in a string) is not
 * plain either: the answer is cautious, never wrong the other way.
 */
export function isPlainSheet(text: string | undefined): boolean {
  return text === undefined || !(text.includes('mergeCell') || text.includes('autoFilter') || text.includes('array') || text.includes('&#'));
}

/** What the cell at a row and column is called among the cells (the numbers are below 2^34, so this is exact). */
const positionOf = (row: number, col: number): number => row * MAX_COL + col;

export class StreamedCells {
  private rows = new Int32Array(1024);
  private cols = new Uint16Array(1024);
  private total = 0;
  private sent = 0;
  private buffer: Array<[string, SpreadsheetCell]> = [];
  private lastRow = -1;
  private lastCol = -1;
  /** Ordinal of each position, made at the first cell that is not after the one before it. */
  private seen: Map<number, number> | undefined;
  /** The cells sent that a later cell with the same reference has replaced. */
  private replaced: Map<number, SpreadsheetCell> | undefined;
  /** What the stream asked the reader to wait for (`chunk` returned it); the reader takes it. */
  waiting: Promise<void> | undefined;

  constructor(private readonly stream: CellStream) {}

  /** How many different cells have been kept. */
  get count(): number {
    return this.total;
  }

  /** The cell at `row`, `col`, as the sheet's map would take it: a new place, or the value of the place it already has. */
  add(row: number, col: number, cell: SpreadsheetCell): void {
    if (this.seen === undefined && (row > this.lastRow || (row === this.lastRow && col > this.lastCol))) {
      this.lastRow = row;
      this.lastCol = col;
    } else {
      this.seen ??= this.positions();
      const prior = this.seen.get(positionOf(row, col));
      if (prior !== undefined) {
        this.replace(prior, cell);
        return;
      }
      this.seen.set(positionOf(row, col), this.total);
    }
    if (this.total === this.rows.length) {
      const rows = new Int32Array(this.total * 2);
      rows.set(this.rows);
      this.rows = rows;
      const cols = new Uint16Array(this.total * 2);
      cols.set(this.cols);
      this.cols = cols;
    }
    this.rows[this.total] = row;
    this.cols[this.total] = col;
    this.total++;
    this.buffer.push([`${row}:${col}`, cell]);
    if (this.buffer.length >= this.stream.chunkCells) this.flush();
  }

  private positions(): Map<number, number> {
    const seen = new Map<number, number>();
    for (let k = 0; k < this.total; k++) seen.set(positionOf(this.rows[k], this.cols[k]), k);
    return seen;
  }

  private replace(ordinal: number, cell: SpreadsheetCell): void {
    if (ordinal >= this.sent) this.buffer[ordinal - this.sent][1] = cell;
    else (this.replaced ??= new Map()).set(ordinal, cell);
  }

  private flush(): void {
    const entries = this.buffer;
    this.buffer = [];
    this.sent += entries.length;
    this.waiting = this.stream.chunk(entries) ?? undefined;
  }

  /** The ordinals of the cells in row order (a stable sort by row, as the sheet's map is indexed), as a cell index for the sweeps. */
  private index(skip: Uint8Array | undefined): { cells: CellIndex; ordinal: number[] } {
    const ordinal: number[] = [];
    for (let k = 0; k < this.total; k++) if (skip === undefined || skip[k] === 0) ordinal.push(k);
    let sorted = true;
    for (let j = 1; j < ordinal.length && sorted; j++) if (this.rows[ordinal[j]] < this.rows[ordinal[j - 1]]) sorted = false;
    if (!sorted) ordinal.sort((a, b) => this.rows[a] - this.rows[b] || a - b);
    return { cells: { keys: [], rows: ordinal.map((k) => this.rows[k]), cols: ordinal.map((k) => this.cols[k]) }, ordinal };
  }

  /** Marks (1) the cells a merge covers but its first, as `dropMergeCovered` removes them; `undefined` when there are none. */
  covered(merges: readonly RangeBounds[]): Uint8Array | undefined {
    if (merges.length === 0 || this.total === 0) return undefined;
    // a cell is covered beyond its own merges when more merges cover it than start on it
    const starts = new Map<number, number>();
    for (const m of merges) {
      const at = positionOf(m.startRow, m.startCol);
      starts.set(at, (starts.get(at) ?? 0) + 1);
    }
    const { cells, ordinal } = this.index(undefined);
    const dropped = new Uint8Array(this.total);
    let any = false;
    sweepCover(cells, merges, countCover(), (cell, covering) => {
      const k = ordinal[cell];
      if (covering > (starts.get(positionOf(this.rows[k], this.cols[k])) ?? 0)) {
        dropped[k] = 1;
        any = true;
      }
    });
    return any ? dropped : undefined;
  }

  /** The greatest row and column of the cells not dropped (0 and 0 for none). */
  extent(dropped: Uint8Array | undefined): { row: number; col: number } {
    let row = 0;
    let col = 0;
    for (let k = 0; k < this.total; k++) {
      if (dropped !== undefined && dropped[k] === 1) continue;
      if (this.rows[k] > row) row = this.rows[k];
      if (this.cols[k] > col) col = this.cols[k];
    }
    return { row, col };
  }

  /** The cells (not dropped) each link range covers, the last range that covers a cell giving its link: the ordinals and the link of each. */
  linked(dropped: Uint8Array | undefined, ranges: readonly RangeBounds[], values: ReadonlyArray<string | SpreadsheetLink>): { ordinals: number[]; values: Array<string | SpreadsheetLink> } {
    const out = { ordinals: [] as number[], values: [] as Array<string | SpreadsheetLink> };
    if (ranges.length === 0 || this.total === 0) return out;
    const { cells, ordinal } = this.index(dropped);
    sweepCover(cells, ranges, lastCover(ranges.length), (cell, last) => {
      if (last < 0) return;
      out.ordinals.push(ordinal[cell]);
      out.values.push(values[last]);
    });
    return out;
  }

  /**
   * Ends the sheet: the changes to the cells not sent yet are made where they are, those to cells sent go to the stream as patches (in messages of at most a chunk), then the last chunk goes, and the
   * stream is told the count. A generator: each promise it yields is one the reader waits for before it goes on.
   */
  *finish(dropped: Uint8Array | undefined, links: { ordinals: number[]; values: Array<string | SpreadsheetLink> }): Generator<Promise<void>, void> {
    const size = this.stream.chunkCells;
    const wait = (w: void | Promise<void>): Promise<void> | undefined => w ?? undefined;
    if (this.waiting !== undefined) yield this.waiting;
    this.waiting = undefined;
    // (the cells of the chunk being filled: a link is put on the cell, a dropped cell leaves)
    for (let j = 0; j < links.ordinals.length; j++) {
      const k = links.ordinals[j];
      if (k >= this.sent) this.buffer[k - this.sent][1].hyperlink = copyOf(links.values[j]);
    }
    if (dropped !== undefined) this.buffer = this.buffer.filter((_, j) => dropped[this.sent + j] === 0);
    if (this.replaced !== undefined) {
      const entries = [...this.replaced];
      for (let at = 0; at < entries.length; at += size) {
        const w = wait(this.stream.patch({ kind: 'replace', entries: entries.slice(at, at + size) }));
        if (w !== undefined) yield w;
      }
    }
    for (let at = 0; at < links.ordinals.length; ) {
      // (the links of the cells sent: in messages of `size`)
      const ordinals: number[] = [];
      const values: Array<string | SpreadsheetLink> = [];
      for (; at < links.ordinals.length && ordinals.length < size; at++) {
        if (links.ordinals[at] >= this.sent) continue;
        ordinals.push(links.ordinals[at]);
        values.push(links.values[at]);
      }
      if (ordinals.length === 0) continue;
      const w = wait(this.stream.patch({ kind: 'link', ordinals, values }));
      if (w !== undefined) yield w;
    }
    if (dropped !== undefined) {
      const ordinals: number[] = [];
      for (let k = 0; k < this.sent; k++) if (dropped[k] === 1) ordinals.push(k);
      for (let at = 0; at < ordinals.length; at += size) {
        const w = wait(this.stream.patch({ kind: 'drop', ordinals: ordinals.slice(at, at + size) }));
        if (w !== undefined) yield w;
      }
    }
    if (this.buffer.length > 0) {
      const entries = this.buffer;
      this.buffer = [];
      const w = wait(this.stream.chunk(entries));
      if (w !== undefined) yield w;
    }
    let lost = 0;
    if (dropped !== undefined) for (let k = 0; k < this.total; k++) lost += dropped[k];
    this.stream.end(this.total - lost);
  }
}

/** A link for one cell: a string as it is, an object as a copy of its own (the cells of a range do not share one). */
export const copyOf = (value: string | SpreadsheetLink): string | SpreadsheetLink => (typeof value === 'string' ? value : { ...value });
