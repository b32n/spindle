import {
  BlockedMap,
  COLUMN_FLAGS_MASK,
  COLUMN_FORMULA,
  COLUMN_KIND_MASK,
  COLUMN_MAX_PLACES,
  COLUMN_EMPTY,
  COLUMN_TEXT,
  cellColumns,
  columnBytes,
  columnsToEntries,
  holdCellChunks,
  type CellChunk,
  type ColumnChunk,
} from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetImportResult, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { StringRestorer } from './intern';
import type { SpreadsheetLink } from '@b32nio/spindle-shared/export/xlsx';
import { copyOf } from '../read/stream-cells';
import { MAX_COL, MAX_ROW } from '../read/cell-ref';
import { isCount, isMap, MAX_CHUNK_CELLS, type BeginMessage, type CellsMessage, type ColumnsMessage, type DoneMessage, type PatchMessage, type PlanMessage, type SheetMessage, type StringsMessage } from './protocol';

/** Whether `value` is an `ArrayBuffer` that this page owns (of any realm; a shared one is not: the worker could change it after it was checked). */
const isOwnBuffer = (value: unknown): value is ArrayBuffer => Object.prototype.toString.call(value) === '[object ArrayBuffer]';

/** Whether `list` is a list of at most `COLUMN_MAX_PLACES` objects. */
const isPlaces = (list: unknown): list is object[] => Array.isArray(list) && list.length <= COLUMN_MAX_PLACES && list.every(isObject);

/**
 * The checks of a `columns` message of `count` cells, none of which is trusted: its buffer is exactly the length of its cells, its lists of styles and number formats are lists of objects that the places
 * name only within them, its kinds are kinds, its rows and columns are within the sheet, its ends of texts do not go down and end at the text, a cell with no text value or formula has none, a cell that has a formula has one,
 * and its links are for cells of the chunk, in rising order. Throws what the first of them that fails is called (`worker-failed`); the chunk, as views over the buffer, when all hold.
 */
function checkColumns(message: ColumnsMessage, count: number): ColumnChunk {
  const { buffer, text, styles, formats, links } = message;
  if (!isOwnBuffer(buffer) || buffer.byteLength !== columnBytes(count)) throw broken('a columns buffer that is not the length of its cells');
  if (typeof text !== 'string') throw broken('a columns text that is not a string');
  if (!isPlaces(styles) || !isPlaces(formats)) throw broken('a columns list of styles or number formats that is not one');
  if (!Array.isArray(links) || links.length > count) throw broken('columns links that are not valid');
  const columns = cellColumns(buffer, count);
  const { rows, cols, kinds, styleIds, formatIds, ends } = columns;
  let end = 0;
  for (let i = 0; i < count; i++) {
    const kind = kinds[i];
    if ((kind & COLUMN_KIND_MASK) > COLUMN_EMPTY || (kind & ~(COLUMN_KIND_MASK | COLUMN_FLAGS_MASK)) !== 0) throw broken('a columns kind that is not a kind');
    if (rows[i] < 0 || rows[i] >= MAX_ROW || cols[i] >= MAX_COL) throw broken('a columns row or column outside the sheet');
    if (styleIds[i] > styles.length || formatIds[i] > formats.length) throw broken('a columns style or number format that is not in the list');
    // (the pieces: the text value, then the formula; each starts where the one before it ends)
    const valueEnd = ends[2 * i];
    const formulaEnd = ends[2 * i + 1];
    if (valueEnd < end || formulaEnd < valueEnd || formulaEnd > text.length) throw broken('columns text ends that are not in order or not in the text');
    if ((kind & COLUMN_KIND_MASK) !== COLUMN_TEXT && valueEnd !== end) throw broken('a columns text for a value that has none');
    if (((kind & COLUMN_FORMULA) !== 0) !== (formulaEnd > valueEnd)) throw broken('a columns formula that does not match its kind');
    end = formulaEnd;
  }
  if (end !== text.length) throw broken('columns text ends that are not in order or not in the text');
  let last = -1;
  for (const link of links) {
    if (!Array.isArray(link) || link.length !== 2 || !isCount(link[0]) || link[0] <= last || link[0] >= count || (typeof link[1] !== 'string' && !isObject(link[1]))) throw broken('columns links that are not valid');
    last = link[0];
  }
  return { count, columns, text, styles, formats, links } as ColumnChunk;
}

/**
 * What takes the cells of one sheet as they arrive, in place of the chunks being held (L10-C): the editor's open builds its model from them as they come. The sheet is one the worker said is plain
 * (`plan`): nothing is said about its cells after the last one but the replacement of a cell and the link of a cell, so the builder is given nothing that drops a cell.
 */
export interface CellBuilder {
  /** The next cells of the sheet, in the reader's order; the rule they break (`undefined` for none: a key that is not `row:col`, or one that came before). The builder holds what it makes of them, not the entries. */
  add(entries: Array<[string, SpreadsheetCell]>): string | undefined;
  /**
   * The next cells of the sheet as columns (`columns` message), checked: the same as `add` for the cells they hold, in the same order, whose cells carry a value, a formula, a style, a number format and a link
   * (not what the reader's `styleIndex`, `sharedString` or `formulaInfo` say). A builder without it is given the cells as pairs (`add`).
   */
  addColumns?(chunk: ColumnChunk): string | undefined;
  /** The cell with this ordinal (its place among the cells added, from 0) is this one, whichever it was; the rule it breaks, if it does. */
  replace(ordinal: number, cell: SpreadsheetCell): string | undefined;
  /** The cell with this ordinal has this link (a copy of its own). */
  link(ordinal: number, link: string | SpreadsheetLink): void;
}

/** A message that breaks the protocol (out of order, the wrong shape or counts that do not add up): the worker is not to be trusted, so the import fails (`worker-failed`). */
const broken = (what: string): ImportError => new ImportError('worker-failed', `The import worker sent something unexpected (${what}).`);

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value);

/** The most digits of a key's row or column that are read exactly (a number of 15 digits is below 2^53). */
const MAX_KEY_DIGITS = 15;

/** The most work (`ResultAssembler.patchWork`) one `patch` message may cost the page, for patches of at most `chunkCells` entries (the bound `SheetCells` documents). */
export const patchWorkBound = (chunkCells: number): number => chunkCells + chunkCells * (chunkCells + 1);

/**
 * The cells of one sheet as they arrive: the chunks, kept as they are, and what tells that no key came twice. A cell's key is `row:col` and the
 * reader makes them in the order of the file, so keys that come in strictly rising order (row, then column, as numbers) cannot repeat, and that is all
 * that is checked for as long as it holds. At the first key that does not (out of order, or not two plain numbers) the keys so far are put in a
 * set, and every key after is added to it: the count of the sheet is then the size of the set, as it was the size of the map the cells were put in.
 *
 * The patches of the worker are applied as each one arrives, and each costs work in proportion to what it names, never to the sheet (the page must not
 * stop for the length of a million drops): a `replace` or `link` is a binary search and a write for each entry; a `drop` takes its cells out of the chunks
 * that hold them, each of those chunks once (the cells after the first one dropped move up), and lets go of a chunk it empties. `work` counts what the
 * patches touched (each entry, each cell moved or looked at, each search); one patch is at most `limit` entries and touches at most `limit` chunks of the
 * cells they hold, so the work of one patch is at most `limit + limit * (chunk size + 1)`, and about `3 * limit` when the cells dropped are in order next
 * to each other (a merge covers a block of cells).
 *
 * What the protocol allows in a patch is checked here, not trusted (`patch` says which rule a patch broke): at most `limit` (`chunkCells`) entries; a
 * cell replaced, or linked, once; no `replace` or `link` after the first `drop` (the reader makes them first, over the cells it keeps or drops); no
 * `drop` of a cell that has been given a link (the reader links the cells that stay). So the entries of each kind are never more than the cells received.
 */
class SheetCells {
  readonly chunks: Array<CellChunk<SpreadsheetCell>> = [];
  /** The ordinal of the first cell of each chunk (the ordinals are those the cells had when they came: dropping cells does not renumber them). */
  private readonly starts: number[] = [];
  private received = 0;
  /** How many cells the drops have taken out. */
  private gone = 0;
  /** The last ordinal dropped (the next drop is above it), and the chunk it was in with the number of cells taken out of that chunk so far. */
  private lastDropped = -1;
  private cursor = -1;
  private removed = 0;
  /** What each cell has had done to it (1: replaced, 2: linked), for the cells that a patch named. */
  private marks = new Uint8Array(0);
  private row = -1;
  private col = -1;
  private seen: Set<string> | undefined;
  /** What the patches have touched since `takeWork` (see above). */
  private work = 0;

  /** `limit`: the most entries in one patch (`chunkCells`). `builder`: what the cells go to instead of being held (the patches go to it too, and none drops a cell). */
  constructor(
    private readonly limit: number,
    private readonly builder?: CellBuilder
  ) {}

  /** Whether the cells are held (as chunks), not given to a builder. */
  get held(): boolean {
    return this.builder === undefined;
  }

  /** How many different keys there are. */
  get distinct(): number {
    return this.seen === undefined ? this.received - this.gone : this.seen.size;
  }

  /** The work done since the last call. */
  takeWork(): number {
    const work = this.work;
    this.work = 0;
    return work;
  }

  /** How many cells the patches have dropped. */
  get dropped(): number {
    return this.gone;
  }

  /** Takes the next chunk as columns (checked): `undefined`, or the rule it broke (the builder refused it); held, the cells are made pairs. */
  addColumns(chunk: ColumnChunk): string | undefined {
    if (this.builder?.addColumns === undefined) return this.add(columnsToEntries(chunk));
    const refused = this.builder.addColumns(chunk);
    if (refused === undefined) this.received += chunk.count;
    return refused;
  }

  /** Takes the next chunk: `undefined`, or the rule it broke (the builder refused it). */
  add(entries: CellChunk<SpreadsheetCell>): string | undefined {
    if (this.builder !== undefined) {
      const refused = this.builder.add(entries);
      if (refused === undefined) this.received += entries.length;
      return refused;
    }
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
    return undefined;
  }

  /** The index of the chunk that has the cell with the ordinal `ordinal` (a whole number below `received`). */
  private chunkOf(ordinal: number): number {
    this.work++;
    let low = 0;
    let high = this.starts.length - 1;
    while (low < high) {
      const mid = (low + high + 1) >> 1;
      if (this.starts[mid] <= ordinal) low = mid;
      else high = mid - 1;
    }
    return low;
  }

  /** The cell with the ordinal `ordinal` (a whole number below `received`, and not dropped: nothing is dropped while a `replace` or `link` is applied): its pair. */
  private pairAt(ordinal: number): [string, SpreadsheetCell] {
    const at = this.chunkOf(ordinal);
    return this.chunks[at][ordinal - this.starts[at]];
  }

  /** Notes that `ordinal` has had `what` done to it; whether it had already. */
  private again(ordinal: number, what: 1 | 2): boolean {
    if (ordinal >= this.marks.length) {
      const grown = new Uint8Array(Math.max(this.received, this.marks.length * 2));
      grown.set(this.marks);
      this.marks = grown;
    }
    const had = (this.marks[ordinal] & what) !== 0;
    this.marks[ordinal] |= what;
    return had;
  }

  /** Makes a change of the worker's to cells already received: `undefined`, or the rule the patch broke (a shape that is wrong, an ordinal outside the cells, ordinals out of order, more entries than a chunk, a cell patched twice or out of turn). */
  patch(patch: unknown): string | undefined {
    if (!isObject(patch)) return 'a patch that is not an object';
    if (patch.kind === 'replace') {
      if (!Array.isArray(patch.entries)) return 'a patch of a kind that is not valid';
      if (patch.entries.length > this.limit) return 'a patch with more entries than a chunk';
      if (this.cursor >= 0) return 'a patch for cells that may be dropped already';
      for (const entry of patch.entries) {
        if (!Array.isArray(entry) || entry.length !== 2 || !this.known(entry[0]) || !isObject(entry[1])) return 'a patch of a kind that is not valid';
        if (this.again(entry[0], 1)) return 'a patch that replaces a cell twice';
      }
      this.work += patch.entries.length;
      for (const [ordinal, cell] of patch.entries as Array<[number, SpreadsheetCell]>) {
        if (this.builder === undefined) this.pairAt(ordinal)[1] = cell;
        else {
          const refused = this.builder.replace(ordinal, cell);
          if (refused !== undefined) return refused;
        }
      }
      return undefined;
    }
    if (patch.kind === 'link') {
      const { ordinals, values } = patch;
      if (!Array.isArray(ordinals) || !Array.isArray(values) || ordinals.length !== values.length) return 'a patch of a kind that is not valid';
      if (ordinals.length > this.limit) return 'a patch with more entries than a chunk';
      if (this.cursor >= 0) return 'a patch for cells that may be dropped already';
      if (!ordinals.every((o) => this.known(o)) || !values.every((v) => typeof v === 'string' || isObject(v))) return 'a patch of a kind that is not valid';
      for (const ordinal of ordinals as number[]) if (this.again(ordinal, 2)) return 'a patch that links a cell twice';
      this.work += ordinals.length;
      ordinals.forEach((ordinal: number, i) => {
        if (this.builder !== undefined) this.builder.link(ordinal, values[i] as string | SpreadsheetLink);
        else this.pairAt(ordinal)[1].hyperlink = copyOf(values[i] as string | SpreadsheetLink);
      });
      return undefined;
    }
    if (patch.kind === 'drop') {
      const { ordinals } = patch;
      if (!Array.isArray(ordinals)) return 'a patch of a kind that is not valid';
      if (ordinals.length > this.limit) return 'a patch with more entries than a chunk';
      if (this.builder !== undefined) return 'a patch that drops cells of a sheet that was built as its cells came';
      let last = this.lastDropped;
      for (const ordinal of ordinals) {
        if (!this.known(ordinal) || ordinal <= last) return 'a patch that drops cells out of order';
        if (this.marks[ordinal] !== undefined && (this.marks[ordinal] & 2) !== 0) return 'a patch that drops a cell that was linked';
        last = ordinal;
      }
      this.drop(ordinals as number[]);
      return undefined;
    }
    return 'a patch of a kind that is not valid';
  }

  private known(ordinal: unknown): ordinal is number {
    return isCount(ordinal) && ordinal < this.received;
  }

  /** Takes the cells with these ordinals (rising, above the last dropped, below `received`) out of their chunks: each chunk once, the cells after the first one moving up. */
  private drop(ordinals: number[]): void {
    this.work += ordinals.length;
    let at = this.cursor;
    let removed = this.removed;
    // the places in the chunk now (the cells taken out of it by earlier patches are not counted in them)
    let places: number[] = [];
    const take = (): void => {
      if (places.length === 0) return;
      const chunk = this.chunks[at];
      let to = places[0];
      let next = 0;
      this.work += chunk.length - to;
      for (let from = to; from < chunk.length; from++) {
        if (next < places.length && places[next] === from) {
          next++;
          this.seen?.delete(chunk[from][0]);
        } else chunk[to++] = chunk[from];
      }
      chunk.length = to;
      removed += places.length;
      places = [];
    };
    for (const ordinal of ordinals) {
      if (at < 0 || (at + 1 < this.starts.length && ordinal >= this.starts[at + 1])) {
        take();
        at = this.chunkOf(ordinal);
        removed = 0;
      }
      places.push(ordinal - this.starts[at] - removed);
    }
    take();
    this.cursor = at;
    this.removed = removed;
    this.gone += ordinals.length;
    if (ordinals.length > 0) this.lastDropped = ordinals[ordinals.length - 1];
  }

  /** Lets go of the chunks the drops have left empty (a pass over the chunks, not the cells). */
  settle(): void {
    if (this.gone === 0) return;
    this.work += this.chunks.length;
    const kept = this.chunks.filter((chunk) => chunk.length > 0);
    this.chunks.length = 0;
    for (const chunk of kept) this.chunks.push(chunk);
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
  /** The work of the patches of the sheets that are done (`patchWork`). */
  private worked = 0;
  /** The long strings the worker sent once (`intern.ts`), put back wherever a message names one. */
  private readonly strings = new StringRestorer();

  /** What the worker said of each sheet (`plan`): whether its cells can be built as they come. */
  private readonly plain = new Map<number, boolean>();

  /**
   * `maxCells`: the most cells the import may deliver over all sheets (the cell limit it ran with). `chunkCells`: the cells in a chunk the worker was asked for, the most entries a patch may have.
   * `builders`: asked for the builder of a sheet the worker has said is plain, when its first chunk comes; a sheet it gives one for is never held (`undefined`: it is held as chunks, as any other).
   */
  constructor(
    private readonly maxCells: number,
    private readonly chunkCells: number = MAX_CHUNK_CELLS,
    private readonly builders?: (index: number) => CellBuilder | undefined
  ) {}

  /** What the patches have touched in all (each entry, each cell moved, each search): the page's cost of the worker's patches, in units it can bound per message (`SheetCells`). */
  get patchWork(): number {
    return this.worked;
  }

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

  plan(message: PlanMessage): void {
    const { index, plain } = message;
    // the worker says it before the first chunk of a sheet it has not sent a cell of, for a sheet the workbook can have
    if (this.builders === undefined || this.sheetsTotal === undefined || this.sheets.length > 0 || !isCount(index) || index >= this.sheetsTotal || index < this.current || this.cells[index] !== undefined || typeof plain !== 'boolean') {
      throw broken('plan');
    }
    this.plain.set(index, plain);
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
    const sheet = (this.cells[index] ??= new SheetCells(this.chunkCells, this.plain.get(index) === true ? this.builders?.(index) : undefined));
    const refused = sheet.add(entries as unknown as CellChunk<SpreadsheetCell>);
    if (refused !== undefined) throw broken(refused);
    this.received += entries.length;
    this.streamed += entries.length;
  }

  /** A chunk of cells as columns: checked as a `cells` message is, and as untrusted input (`checkColumns`), then given to the sheet's builder (or held as pairs). */
  columnsChunk(message: ColumnsMessage): void {
    const { index } = message;
    // the worker sends columns only for a sheet it said is plain, to a page that asked it to say (`direct`), and for the cells of a sheet the workbook can have, never after a head, never for an earlier sheet than the last
    if (this.builders === undefined || this.sheetsTotal === undefined || this.sheets.length > 0 || !isCount(index) || index >= this.sheetsTotal || index < this.current) throw broken('columns');
    if (this.plain.get(index) !== true) throw broken('columns for a sheet that was not said to be plain');
    const count = message.count;
    if (!isCount(count) || count > this.chunkCells) throw broken('columns of more cells than a chunk');
    if (this.streamed + count > this.maxCells) throw broken('more cells than the import limit allows');
    if (this.strings.restore([message.styles, message.formats, message.links]) === undefined) throw broken('a string that is not in the table');
    const chunk = checkColumns(message, count);
    this.current = index;
    const sheet = (this.cells[index] ??= new SheetCells(this.chunkCells, this.builders(index)));
    const refused = sheet.addColumns(chunk);
    if (refused !== undefined) throw broken(refused);
    this.received += count;
    this.streamed += count;
  }

  patch(message: PatchMessage): void {
    const { index } = message;
    // a patch names cells of the sheet whose cells are arriving, before the sheet's head
    const held = this.cells[index];
    if (this.sheetsTotal === undefined || this.sheets.length > 0 || index !== this.current || held === undefined) throw broken('patch');
    if (this.strings.restore(message.patch) === undefined) throw broken('a string that is not in the table');
    const refused = held.patch(message.patch);
    this.worked += held.takeWork();
    if (refused !== undefined) throw broken(refused);
  }

  sheet(message: SheetMessage): void {
    if (this.sheetsTotal === undefined || message.index !== this.sheets.length || message.index >= this.sheetsTotal || !isCount(message.cellCount) || !isObject(message.sheet) || !isMap(message.sheet.cells) || message.sheet.cells.size !== 0) {
      throw broken('sheet');
    }
    if (this.strings.restore(message.sheet) === undefined) throw broken('a string that is not in the table');
    // (a key sent twice would leave the sheet with fewer cells than it declared)
    const held = this.cells[message.index];
    // (the cells the worker dropped leave the cells received: they were counted when they came)
    held?.settle();
    this.received -= held?.dropped ?? 0;
    this.worked += held?.takeWork() ?? 0;
    const distinct = held === undefined ? 0 : held.distinct;
    if (distinct !== message.cellCount) throw broken('a sheet whose cells are not the number it declared');
    // the head's own map is replaced by the cells, in the same place among its keys: held as the chunks they came in, and made a map when something reads them as one (`cell-chunks.ts`)
    // (a key that came twice is counted once here and twice in `received`, so `done` refuses the import: no consumer has a sheet that holds a key more than once)
    if (held === undefined || !held.held) message.sheet.cells = new BlockedMap<SpreadsheetCell>();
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
