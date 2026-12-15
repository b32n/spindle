import type { SpreadsheetCell } from '@b32nio/spindle-shared/export/xlsx';
import { DEFAULT_IMPORT_LIMITS } from '../../common/safe-zip';
import { importXlsx } from '../reader';
import { importXlsxInWorker } from '../worker/client';
import { outcome } from '../worker/probes/diff-logic';
import { channelWorker } from '../worker/test-support';
import { DEFAULT_THEME_COLORS } from './colors';
import { readBudget, readSheet, readSheetStreamed, type ReadBudget } from './sheet';
import { parseStyles } from './styles';
import type { CellStream } from './stream-cells';
import { el, MAIN_NS, REL_NS, relsXml, zipOf } from './test-support';

// A sheet cut off right after a cell (no `</row>`, no `</sheetData>`): the scan ends at the end of the text, and the last cell may be the one that fills a chunk, so a chunk is held
// back (the stream is not ready for it) when the scan has already read to the end. The cells must then be read once and the budget spent once, as the calling thread's read does.

const HEAD = `<worksheet ${MAIN_NS} ${REL_NS}><sheetData>`;
const cell = (n: number): string => `<c r="${String.fromCharCode(65 + n)}1"><v>${n + 1}</v></c>`;
const cellsOf = (count: number): string => Array.from({ length: count }, (_, n) => cell(n)).join('');

/** Sheets that end without a `</row>`: right after a cell, after a row that was closed, inside a tag, and inside a value. */
const SHEETS: Record<string, string> = {
  'four cells, right after the last cell': `${HEAD}<row r="1">${cellsOf(4)}`,
  'three cells': `${HEAD}<row r="1">${cellsOf(3)}`,
  'five cells': `${HEAD}<row r="1">${cellsOf(5)}`,
  'one cell': `${HEAD}<row r="1">${cellsOf(1)}`,
  'six cells over two rows, the second left open': `${HEAD}<row r="1">${cellsOf(3)}</row><row r="2">${cellsOf(3).replace(/1"/g, '2"')}`,
  'cells of a closed row, no sheetData end': `${HEAD}<row r="1">${cellsOf(4)}</row>`,
  'cells without references': `${HEAD}<row r="1">${'<c><v>1</v></c>'.repeat(4)}`,
  'a cell twice, the second one the last': `${HEAD}<row r="1">${cellsOf(3)}<c r="A1"><v>9</v></c>`,
  'cut inside the tag of the next cell': `${HEAD}<row r="1">${cellsOf(4)}<c r="E1"`,
  'cut inside the next cell, after its start tag': `${HEAD}<row r="1">${cellsOf(4)}<c r="E1">`,
  'cut inside the value of the next cell': `${HEAD}<row r="1">${cellsOf(4)}<c r="E1"><v>5`,
  'cut inside the end tag of the last cell': `${HEAD}<row r="1">${cellsOf(3)}<c r="D1"><v>4</v></`,
  'cut inside the start tag of a row': `${HEAD}<row r="1">${cellsOf(4)}</row><ro`,
  'cut right after a start tag': `${HEAD}<row r="1">${cellsOf(2)}<`,
};

const NAMES = Object.keys(SHEETS);
/** The sheets whose cells the reader patches afterwards (a repeated reference): their stream result is the cells and the patches, which the worker tests put together. */
const PATCHED = new Set(['a cell twice, the second one the last']);
const CHUNKS = [1, 2, 3, 4, 5, 2_000];
const REF = { name: 'S', sheetId: 1, state: 'visible' as const, relId: 'rId1', kind: 'worksheet' as const, part: 'xl/worksheets/sheet1.xml', rels: [], commentParts: { threadedComments: [] } };

const context = (budget: ReadBudget, warnings: string[]) => ({
  styles: parseStyles(el(`<styleSheet ${MAIN_NS}/>`), DEFAULT_THEME_COLORS),
  sharedStrings: [],
  colors: { themeColors: DEFAULT_THEME_COLORS },
  budget,
  warn: (m: string) => void warnings.push(m),
});

interface Read {
  keys: string[];
  values: unknown[];
  warnings: string[];
  cells: number;
  scanned: number;
  limit: unknown;
}

const spent = (budget: ReadBudget, rest: Omit<Read, 'cells' | 'scanned' | 'limit'>): Read => ({ ...rest, cells: budget.cells, scanned: budget.scanned, limit: [...budget.loss.items()] });

/** The calling thread's read of `xml`. */
function direct(xml: string): Read {
  const warnings: string[] = [];
  const budget = readBudget(DEFAULT_IMPORT_LIMITS);
  const sheet = readSheet(xml, REF, context(budget, warnings));
  return spent(budget, { keys: [...sheet.cells.keys()], values: [...sheet.cells.values()].map((c) => c.value), warnings });
}

/** The streamed read of `xml`; `slow`: the stream returns, for every chunk, a promise that is done a turn later. */
async function streamed(xml: string, chunkCells: number, slow: boolean): Promise<Read> {
  const warnings: string[] = [];
  const budget = readBudget(DEFAULT_IMPORT_LIMITS);
  const pairs: Array<[string, SpreadsheetCell]> = [];
  const stream: CellStream = {
    chunkCells,
    chunk: (entries) => {
      pairs.push(...entries);
      return slow ? new Promise<void>((resolve) => setImmediate(resolve)) : undefined;
    },
    patch: () => undefined,
    end: () => undefined,
  };
  await readSheetStreamed(xml, REF, { ...context(budget, warnings), stream });
  return spent(budget, { keys: pairs.map(([k]) => k), values: pairs.map(([, c]) => c.value), warnings });
}

describe('a sheet cut off after a cell, with a chunk held back by the stream', () => {
  it.each(NAMES.filter((n) => !PATCHED.has(n)))('%s: the cells, the warnings and the budget are the calling thread\'s, at every chunk size', async (name) => {
    const expected = direct(SHEETS[name]);
    for (const chunkCells of CHUNKS) {
      for (const slow of [true, false]) expect({ name, chunkCells, slow, ...(await streamed(SHEETS[name], chunkCells, slow)) }).toEqual({ name, chunkCells, slow, ...expected });
    }
  });

  it('spends the budget once for each cell: four cells cost four cells and four elements, whatever the chunk', async () => {
    const full = readBudget(DEFAULT_IMPORT_LIMITS);
    const xml = SHEETS['four cells, right after the last cell'];
    for (const chunkCells of [1, 2, 4]) {
      const read = await streamed(xml, chunkCells, true);
      expect(read.keys).toEqual(['0:0', '0:1', '0:2', '0:3']);
      expect(full.cells - read.cells).toBe(4);
      // the row element and each cell element
      expect(full.scanned - read.scanned).toBe(5);
    }
    expect(full.cells - direct(xml).cells).toBe(4);
    expect(full.scanned - direct(xml).scanned).toBe(5);
  });

  it('does not cut a sheet at the cell limit when it is cut off after exactly that many cells', async () => {
    // a rescan from a stale position would count the held cells twice and the budget would run out before the end
    const xml = SHEETS['four cells, right after the last cell'];
    const budget = readBudget({ ...DEFAULT_IMPORT_LIMITS, maxTotalCells: 4 });
    const warnings: string[] = [];
    const pairs: unknown[] = [];
    const stream: CellStream = { chunkCells: 2, chunk: (e) => {
        pairs.push(...e);
        return new Promise<void>((r) => setImmediate(r));
      },
      patch: () => undefined, end: () => undefined };
    await readSheetStreamed(xml, REF, { ...context(budget, warnings), stream });
    expect(pairs).toHaveLength(4);
    expect(budget.cells).toBe(0);
    expect(warnings.filter((w) => w.includes('maxTotalCells'))).toEqual([]);
  });
});

describe('a cut off sheet through the worker', () => {
  const book = (xml: string): Promise<Uint8Array> =>
    zipOf({
      '_rels/.rels': relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]),
      'xl/workbook.xml': `<workbook ${MAIN_NS} ${REL_NS}><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      'xl/_rels/workbook.xml.rels': relsXml([['rId1', 'worksheet', 'worksheets/sheet1.xml']]),
      'xl/worksheets/sheet1.xml': xml,
    });

  it.each(NAMES)('%s: the same outcome as the calling thread, at every chunk size and credit', async (name) => {
    const bytes = await book(SHEETS[name]);
    const expected = await outcome(() => importXlsx(bytes));
    expect(expected.startsWith('ok ')).toBe(true);
    for (const chunkCells of CHUNKS) {
      for (const credit of [1, 2, undefined]) {
        const viaWorker = await outcome(() => importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells, credit }));
        expect({ chunkCells, credit, viaWorker }).toEqual({ chunkCells, credit, viaWorker: expected });
      }
    }
  });
});
