import type { SpreadsheetCell, SpreadsheetImportResult, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { StringRestorer } from './intern';
import { isMap, type BeginMessage, type CellsMessage, type DoneMessage, type SheetMessage, type StringsMessage } from './protocol';

/** A message that breaks the protocol (out of order, the wrong shape or counts that do not add up): the worker is not to be trusted, so the import fails (`worker-failed`). */
const broken = (what: string): ImportError => new ImportError('worker-failed', `The import worker sent something unexpected (${what}).`);

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value);
const isCount = (value: unknown): value is number => typeof value === 'number' && Number.isInteger(value) && value >= 0;

/**
 * The main side of the chunk protocol: puts the messages of one import back together into the result `importXlsx` gives. Every message is
 * checked against what the protocol allows next (the sheet index, the cells declared, the total against `maxCells`, the shape of every
 * pair), and a violation throws an `ImportError` (`worker-failed`): a worker the host supplied is not trusted with the editor's model.
 */
export class ResultAssembler {
  /** The cells of each sheet that has had some (a sparse list: a sheet with none has no entry), until its head arrives. */
  private readonly cells: Array<Map<string, SpreadsheetCell>> = [];
  private readonly sheets: SpreadsheetSheet[] = [];
  private sheetsTotal: number | undefined;
  private received = 0;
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
    if (this.received + entries.length > this.maxCells) throw broken('more cells than the import limit allows');
    if (this.strings.restore(entries) === undefined) throw broken('a string that is not in the table');
    this.current = index;
    let map = this.cells[index];
    if (map === undefined) map = this.cells[index] = new Map();
    for (const entry of entries) {
      if (!Array.isArray(entry) || entry.length !== 2 || typeof entry[0] !== 'string' || !isObject(entry[1])) throw broken('a cell');
      map.set(entry[0], entry[1] as unknown as SpreadsheetCell);
    }
    this.received += entries.length;
  }

  sheet(message: SheetMessage): void {
    if (this.sheetsTotal === undefined || message.index !== this.sheets.length || message.index >= this.sheetsTotal || !isCount(message.cellCount) || !isObject(message.sheet) || !isMap(message.sheet.cells) || message.sheet.cells.size !== 0) {
      throw broken('sheet');
    }
    if (this.strings.restore(message.sheet) === undefined) throw broken('a string that is not in the table');
    // (a key sent twice would leave the sheet with fewer cells than it declared)
    const map = this.cells[message.index] ?? new Map<string, SpreadsheetCell>();
    if (map.size !== message.cellCount) throw broken('a sheet whose cells are not the number it declared');
    // the head's own map is replaced by the filled one, in the same place among its keys
    message.sheet.cells = map;
    delete this.cells[message.index];
    this.claimed += map.size;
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
