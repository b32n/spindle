import { BlockedMap, holdCellChunks, type CellChunk } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetImportResult, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { StringRestorer } from './intern';
import type { SpreadsheetLink } from '@b32nio/spindle-shared/export/xlsx';
import { copyOf } from '../read/stream-cells';
import { isCount, isMap, type BeginMessage, type CellsMessage, type DoneMessage, type PatchMessage, type SheetMessage, type StringsMessage } from './protocol';

/** A message that breaks the protocol (out of order, the wrong shape or counts that do not add up): the worker is not to be trusted, so the import fails (`worker-failed`). */
const broken = (what: string): ImportError => new ImportError('worker-failed', `The import worker sent something unexpected (${what}).`);

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value);

/** The most digits of a key's row or column that are read exactly (a number of 15 digits is below 2^53). */
const MAX_KEY_DIGITS = 15;

/**
 * The cells of one sheet as they arrive: the chunks, kept as they are, and what tells that no key came twice. A cell's key is `row:col` and the
 * reader makes them in the order of the file, so keys that come in strictly rising order (row, then column, as numbers) cannot repeat, and that is all
 * that is checked for as long as it holds. At the first key that does not (out of order, or not two plain numbers) the keys so far are put in a
 * set, and every key after is added to it: the count of the sheet is then the size of the set, as it was the size of the map the cells were put in.
 */
class SheetCells {
  readonly chunks: Array<CellChunk<SpreadsheetCell>> = [];
  /** The ordinal of the first cell of each chunk. */
  private readonly starts: number[] = [];
  private received = 0;
  /** The ordinals of the cells the worker has dropped (rising). */
  private readonly dropped: number[] = [];
  private row = -1;
  private col = -1;
  private seen: Set<string> | undefined;

  /** How many different keys there are. */
  get distinct(): number {
    return this.seen === undefined ? this.received : this.seen.size;
  }

  add(entries: CellChunk<SpreadsheetCell>): void {
    this.starts.push(this.received);
    for (let i = 0; i < entries.length; i++) {
      const key = entries[i][0];
      if (this.seen !== undefined) this.seen.add(key);
      else if (!this.follows(key)) {
        this.seen = new Set();
        for (const chunk of this.chunks) for (const [earlier] of chunk) this.seen.add(earlier);
        for (let j = 0; j < i; j++) this.seen.add(entries[j][0]);
        this.seen.add(key);
      }
    }
    this.received += entries.length;
    this.chunks.push(entries);
  }

  /** The cell with the ordinal `ordinal` (a whole number below `size`): its pair. */
  private pairAt(ordinal: number): [string, SpreadsheetCell] {
    let low = 0;
    let high = this.starts.length - 1;
    while (low < high) {
      const mid = (low + high + 1) >> 1;
      if (this.starts[mid] <= ordinal) low = mid;
      else high = mid - 1;
    }
    return this.chunks[low][ordinal - this.starts[low]];
  }

  /** Makes a change of the worker's to cells already received; false when it is not one the protocol has (a shape that is wrong, an ordinal outside the cells, ordinals out of order). */
  patch(patch: unknown): boolean {
    if (!isObject(patch)) return false;
    if (patch.kind === 'replace') {
      if (!Array.isArray(patch.entries)) return false;
      for (const entry of patch.entries) {
        if (!Array.isArray(entry) || entry.length !== 2 || !this.known(entry[0]) || !isObject(entry[1])) return false;
      }
      for (const [ordinal, cell] of patch.entries as Array<[number, SpreadsheetCell]>) this.pairAt(ordinal)[1] = cell;
      return true;
    }
    if (patch.kind === 'link') {
      const { ordinals, values } = patch;
      if (!Array.isArray(ordinals) || !Array.isArray(values) || ordinals.length !== values.length) return false;
      if (!ordinals.every((o) => this.known(o)) || !values.every((v) => typeof v === 'string' || isObject(v))) return false;
      ordinals.forEach((ordinal: number, i) => {
        this.pairAt(ordinal)[1].hyperlink = copyOf(values[i] as string | SpreadsheetLink);
      });
      return true;
    }
    if (patch.kind === 'drop') {
      const { ordinals } = patch;
      if (!Array.isArray(ordinals)) return false;
      let last = this.dropped.length > 0 ? this.dropped[this.dropped.length - 1] : -1;
      for (const ordinal of ordinals) {
        if (!this.known(ordinal) || ordinal <= last) return false;
        last = ordinal;
      }
      for (const ordinal of ordinals as number[]) this.dropped.push(ordinal);
      return true;
    }
    return false;
  }

  private known(ordinal: unknown): ordinal is number {
    return isCount(ordinal) && ordinal < this.received;
  }

  /** Takes the dropped cells out of the chunks (a chunk that is left empty is let go); returns how many there were. */
  settle(): number {
    const count = this.dropped.length;
    if (count === 0) return 0;
    let next = 0;
    for (let c = 0; c < this.chunks.length && next < count; c++) {
      const end = c + 1 < this.starts.length ? this.starts[c + 1] : this.received;
      const first = next;
      while (next < count && this.dropped[next] < end) next++;
      if (next === first) continue;
      const chunk = this.chunks[c];
      const gone = new Set(this.dropped.slice(first, next).map((o) => o - this.starts[c]));
      this.chunks[c] = chunk.filter((pair, at) => {
        if (!gone.has(at)) return true;
        this.seen?.delete(pair[0]);
        return false;
      });
    }
    // (a chunk the drops emptied is not kept)
    const kept = this.chunks.filter((chunk) => chunk.length > 0);
    this.chunks.length = 0;
    for (const chunk of kept) this.chunks.push(chunk);
    this.received -= count;
    this.dropped.length = 0;
    return count;
  }

  /** Whether `key` is `row:col`, two numbers of plain digits, after the last key in the order (row, then column); the last key is then this one. */
  private follows(key: string): boolean {
    const n = key.length;
    let i = 0;
    let row = 0;
    for (; i < n; i++) {
      const d = key.charCodeAt(i) - 48;
      if (d < 0 || d > 9) break;
      row = row * 10 + d;
    }
    if (i === 0 || i > MAX_KEY_DIGITS || key.charCodeAt(i) !== 58) return false;
    const start = ++i;
    let col = 0;
    for (; i < n; i++) {
      const d = key.charCodeAt(i) - 48;
      if (d < 0 || d > 9) return false;
      col = col * 10 + d;
    }
    if (i === start || i - start > MAX_KEY_DIGITS || row < this.row || (row === this.row && col <= this.col)) return false;
    this.row = row;
    this.col = col;
    return true;
  }
}

/**
 * The main side of the chunk protocol: puts the messages of one import back together into the result `importXlsx` gives. Every message is
 * checked against what the protocol allows next (the sheet index, the cells declared, the total against `maxCells`, the shape of every
 * pair), and a violation throws an `ImportError` (`worker-failed`): a worker the host supplied is not trusted with the editor's model.
 */
export class ResultAssembler {
  /** The cells of each sheet that has had some (a sparse list: a sheet with none has no entry), until its head arrives. */
  private readonly cells: SheetCells[] = [];
  private readonly sheets: SpreadsheetSheet[] = [];
  private sheetsTotal: number | undefined;
  private received = 0;
  /** Cells that the chunks have held (the cell limit is for these: a cell a merge drops was counted against it). */
  private streamed = 0;
  /** Cells that sheet heads have claimed. */
  private claimed = 0;
  /** The sheet cells are for now (the index never goes down). */
  private current = 0;
  private finished = false;
  /** The long strings the worker sent once (`intern.ts`), put back wherever a message names one. */
  private readonly strings = new StringRestorer();

  /** `maxCells`: the most cells the import may deliver over all sheets (the cell limit it ran with). */
  constructor(private readonly maxCells: number) {}

  /** The sheet whose cells are arriving, or the number of sheets in all once their heads are here. */
  get sheetsDone(): number {
    return this.sheets.length > 0 ? this.sheets.length : this.current;
  }

  get total(): number | undefined {
    return this.sheetsTotal;
  }

  get cellsReceived(): number {
    return this.received;
  }

  begin(message: BeginMessage): void {
    if (this.sheetsTotal !== undefined || !isCount(message.sheetsTotal)) throw broken('begin');
    this.sheetsTotal = message.sheetsTotal;
  }

  addStrings(message: StringsMessage): void {
    if (this.sheetsTotal === undefined || !this.strings.add(message.first, message.list)) throw broken('strings');
  }

  cellsChunk(message: CellsMessage): void {
    const { index, entries } = message;
    // a sheet's cells come once the zip is open (`begin`), for a sheet the workbook can have, never after a head, and never for an earlier sheet than the last
    if (this.sheetsTotal === undefined || this.sheets.length > 0 || !isCount(index) || index >= this.sheetsTotal || index < this.current || !Array.isArray(entries)) throw broken('cells');
    if (this.streamed + entries.length > this.maxCells) throw broken('more cells than the import limit allows');
    if (this.strings.restore(entries) === undefined) throw broken('a string that is not in the table');
    this.current = index;
    for (const entry of entries) {
      if (!Array.isArray(entry) || entry.length !== 2 || typeof entry[0] !== 'string' || !isObject(entry[1])) throw broken('a cell');
    }
    (this.cells[index] ??= new SheetCells()).add(entries as unknown as CellChunk<SpreadsheetCell>);
    this.received += entries.length;
    this.streamed += entries.length;
  }

  patch(message: PatchMessage): void {
    const { index } = message;
    // a patch names cells of the sheet whose cells are arriving, before the sheet's head
    const held = this.cells[index];
    if (this.sheetsTotal === undefined || this.sheets.length > 0 || index !== this.current || held === undefined) throw broken('patch');
    if (this.strings.restore(message.patch) === undefined) throw broken('a string that is not in the table');
    if (!held.patch(message.patch)) throw broken('a patch');
  }

  sheet(message: SheetMessage): void {
    if (this.sheetsTotal === undefined || message.index !== this.sheets.length || message.index >= this.sheetsTotal || !isCount(message.cellCount) || !isObject(message.sheet) || !isMap(message.sheet.cells) || message.sheet.cells.size !== 0) {
      throw broken('sheet');
    }
    if (this.strings.restore(message.sheet) === undefined) throw broken('a string that is not in the table');
    // (a key sent twice would leave the sheet with fewer cells than it declared)
    const held = this.cells[message.index];
    // (the cells the worker dropped leave the cells received: they were counted when they came)
    this.received -= held?.settle() ?? 0;
    const distinct = held === undefined ? 0 : held.distinct;
    if (distinct !== message.cellCount) throw broken('a sheet whose cells are not the number it declared');
    // the head's own map is replaced by the cells, in the same place among its keys: held as the chunks they came in, and made a map when something reads them as one (`cell-chunks.ts`)
    // (a key that came twice is counted once here and twice in `received`, so `done` refuses the import: no consumer has a sheet that holds a key more than once)
    if (held === undefined) message.sheet.cells = new BlockedMap<SpreadsheetCell>();
    else holdCellChunks(message.sheet as { cells: Map<string, SpreadsheetCell> }, held.chunks, distinct);
    delete this.cells[message.index];
    this.claimed += distinct;
    this.sheets.push(message.sheet);
  }

  done(message: DoneMessage): SpreadsheetImportResult {
    // cells that no sheet claimed are not accepted
    if (this.finished || !isObject(message.result) || message.sheets !== this.sheets.length || message.cells !== this.received || this.claimed !== this.received || !Array.isArray(message.result.warnings)) {
      throw broken('done');
    }
    if (this.strings.restore(message.result) === undefined) throw broken('a string that is not in the table');
    this.finished = true;
    // the sheets first, as the reader's own result has them; a `sheets` key in what the worker sent is not the validated sheets and is dropped
    const { sheets: _ignored, ...rest } = message.result as Record<string, unknown>;
    return { sheets: this.sheets, ...rest } as unknown as SpreadsheetImportResult;
  }
}
