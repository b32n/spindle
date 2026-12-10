import type { SpreadsheetCell, SpreadsheetImportResult, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { isMap, type BeginMessage, type CellsMessage, type DoneMessage, type SheetMessage } from './protocol';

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
  private readonly sheets: SpreadsheetSheet[] = [];
  private declared = 0;
  private cells = 0;
  private sheetsTotal: number | undefined;
  private finished: SpreadsheetImportResult | undefined;

  /** `maxCells`: the most cells the import may deliver over all sheets (the cell limit it ran with). */
  constructor(private readonly maxCells: number) {}

  get sheetsDone(): number {
    return this.sheets.length;
  }

  get total(): number | undefined {
    return this.sheetsTotal;
  }

  get cellsReceived(): number {
    return this.cells;
  }

  begin(message: BeginMessage): void {
    if (this.sheetsTotal !== undefined || this.sheets.length > 0 || !isCount(message.sheetsTotal)) throw broken('begin');
    this.sheetsTotal = message.sheetsTotal;
  }

  sheet(message: SheetMessage): void {
    this.closeSheet();
    if (message.index !== this.sheets.length || !isCount(message.cellCount) || !isObject(message.sheet) || !isMap(message.sheet.cells) || message.sheet.cells.size !== 0) {
      throw broken('sheet');
    }
    if (this.cells + message.cellCount > this.maxCells) throw broken('more cells than the import limit allows');
    this.declared = message.cellCount;
    this.sheets.push(message.sheet);
  }

  cellsChunk(message: CellsMessage): void {
    const sheet = this.sheets[message.index];
    // only the sheet being delivered (the last) takes cells
    if (message.index !== this.sheets.length - 1 || sheet === undefined || !Array.isArray(message.entries)) throw broken('cells');
    if (sheet.cells.size + message.entries.length > this.declared) throw broken('more cells than the sheet declared');
    for (const entry of message.entries) {
      if (!Array.isArray(entry) || entry.length !== 2 || typeof entry[0] !== 'string' || !isObject(entry[1])) throw broken('a cell');
      sheet.cells.set(entry[0], entry[1] as unknown as SpreadsheetCell);
    }
    this.cells += message.entries.length;
  }

  /** The last sheet must have had all its cells. */
  private closeSheet(): void {
    // (a key sent twice would leave the sheet with fewer cells than it declared)
    if (this.sheets.length > 0 && this.sheets[this.sheets.length - 1].cells.size !== this.declared) throw broken('a sheet with fewer cells than it declared');
  }

  done(message: DoneMessage): SpreadsheetImportResult {
    this.closeSheet();
    if (this.finished !== undefined || !isObject(message.result) || message.sheets !== this.sheets.length || message.cells !== this.cells || !Array.isArray(message.result.warnings)) {
      throw broken('done');
    }
    // the sheets first, as the reader's own result has them
    this.finished = { sheets: this.sheets, ...message.result };
    return this.finished;
  }
}
