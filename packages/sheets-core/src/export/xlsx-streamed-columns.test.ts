import { cellColumns, type ColumnChunk } from '@b32nio/spindle-shared';
import type { SpreadsheetCell } from '@b32nio/spindle-shared/export/xlsx';
import { encodeColumns } from '../../../io/src/xlsx/worker/columns';
import { StringTable } from '../../../io/src/xlsx/worker/intern';
import { FormatPool } from '../format-pool';
import { runPaced } from '../slices';
import { StylePool } from '../style-pool';
import { StreamedSheet, type FinishContext } from './xlsx-streamed';
import { StyleImport } from './xlsx-style';

// The cells of a chunk of columns built into the model (`StreamedSheet.addColumns`) are the cells the same chunk as pairs builds (`add`): the store, its keys and ids, the formats and what `finish` makes of them.

const BOLD = { bold: true };
const RED = { fontColor: '#ff0000' };
const KG = { code: '0.00" kg"' };
const PCT = { code: '0.0%' };

/** The chunk of columns of these pairs, as the page has them (the way the worker made them, through a clone). */
function chunkOf(entries: Array<[string, SpreadsheetCell]>): ColumnChunk {
  const encoded = encodeColumns(0, entries, new StringTable());
  expect(encoded).toBeDefined();
  const message = structuredClone((encoded as NonNullable<typeof encoded>).message);
  return { count: message.count, columns: cellColumns(message.buffer, message.count), text: message.text, styles: message.styles, formats: message.formats, links: message.links };
}

const context = (): FinishContext & { pools: { styles: StylePool; formats: FormatPool } } => {
  const pools = { styles: new StylePool(), formats: new FormatPool() };
  return { styles: new StyleImport(pools.styles, pools.formats), fromFile: (f) => f.toUpperCase(), usable: new Set(), multi: new Set(), meter: { done: 0 }, pools };
};

const finish = async (sheet: StreamedSheet, ctx: FinishContext): Promise<unknown> => runPaced(sheet.finish(ctx), { sliceMs: 1e9, now: () => 0, pause: async () => undefined });

/** Everything a sheet holds that a test can compare. */
const held = (sheet: StreamedSheet): unknown => ({
  count: sheet.count,
  max: [sheet.maxRow, sheet.maxCol],
  // (the ids are made at random: a cell is told by its place)
  cells: [...sheet.sheet.cells].map(([key, cell]) => [sheet.sheet.stableKeyToIndices(key), cell]),
  ids: [...sheet.sheet.entries()].map(([row, col]) => [row, col]),
});

const SAMPLE: Array<[string, SpreadsheetCell]> = [
  ['0:0', { value: 1.5, style: BOLD }],
  ['0:1', { value: 'text', style: BOLD, numberFormat: KG }],
  ['0:5', { value: false, formula: 'a1+1' }],
  ['2:0', { value: true, style: RED, hyperlink: 'https://example.com/' }],
  ['2:1', { value: null, style: RED, numberFormat: PCT }],
  ['2:2', { value: 3, formula: 'b1', hyperlink: { location: 'S1!A1', tooltip: 't' } }],
  ['3:0', { value: 'x', hyperlink: 'javascript:alert(1)' }],
  ['9:3', { value: -0, numberFormat: KG }],
];

describe('StreamedSheet.addColumns', () => {
  it('builds what add builds of the same cells: the store, its order, its ids, the extent and, after finish, the pools', async () => {
    const pairs = new StreamedSheet();
    expect(pairs.add(SAMPLE.slice(0, 4))).toBeUndefined();
    expect(pairs.add(SAMPLE.slice(4))).toBeUndefined();
    const columns = new StreamedSheet();
    expect(columns.addColumns(chunkOf(SAMPLE.slice(0, 4)))).toBeUndefined();
    expect(columns.addColumns(chunkOf(SAMPLE.slice(4)))).toBeUndefined();
    expect(held(columns)).toEqual(held(pairs));
    expect([...columns.sheet.cells.values()].map((c) => Object.keys(c))).toEqual([...pairs.sheet.cells.values()].map((c) => Object.keys(c)));
    const a = context();
    const b = context();
    expect(await finish(columns, a)).toEqual(await finish(pairs, b));
    expect([...columns.sheet.cells.values()]).toEqual([...pairs.sheet.cells.values()]);
    expect(Object.keys(columns.sheet.cells.values().next().value as object)).toEqual(Object.keys(pairs.sheet.cells.values().next().value as object));
    expect(a.pools.styles).toEqual(b.pools.styles);
    expect(a.pools.formats).toEqual(b.pools.formats);
    expect(a.meter.done).toBe(8);
    // the link that the editor does not take is not kept
    expect(columns.sheet.cells.get([...columns.sheet.cells.keys()][6])).toEqual({ value: 'x' });
  });

  it('puts the link of a cell of a later chunk on that cell, not on one of an earlier chunk', () => {
    const sheet = new StreamedSheet();
    sheet.addColumns(chunkOf([['0:0', { value: 1 }], ['0:1', { value: 2 }]]));
    sheet.addColumns(chunkOf([['1:0', { value: 3 }], ['1:1', { value: 4, hyperlink: 'https://e.com/' }], ['1:2', { value: 5 }]]));
    expect([...sheet.sheet.cells.values()].map((c) => c.hyperlink)).toEqual([undefined, undefined, undefined, 'https://e.com/', undefined]);
  });

  it('refuses a cell sent twice, within a chunk and across chunks, and counts what it took', () => {
    const across = new StreamedSheet();
    expect(across.addColumns(chunkOf([['0:0', { value: 1 }], ['0:1', { value: 2 }]]))).toBeUndefined();
    expect(across.addColumns(chunkOf([['0:1', { value: 3 }]]))).toBe('a cell sent twice');
    const within = new StreamedSheet();
    expect(within.addColumns(chunkOf([['0:0', { value: 1 }], ['0:0', { value: 2 }]]))).toBe('a cell sent twice');
  });

  it('takes the patches by ordinal as it does for cells given as pairs', async () => {
    const sheet = new StreamedSheet();
    sheet.addColumns(chunkOf([['0:0', { value: 1, style: BOLD }], ['0:1', { value: 2, numberFormat: KG }], ['1:0', { value: 3 }]]));
    expect(sheet.replace(1, { value: 'new', style: RED })).toBeUndefined();
    sheet.link(2, 'https://e.com/');
    const ctx = context();
    await finish(sheet, ctx);
    const cells = [...sheet.sheet.cells.values()];
    expect(cells.map((c) => c.value)).toEqual([1, 'new', 3]);
    expect(cells[2].hyperlink).toBe('https://e.com/');
    expect(cells[0].styleId).toBeDefined();
    expect(cells[1].styleId).toBeDefined();
    expect(cells[1].formatId).toBeUndefined();
  });

  it('builds a chunk of no cells', () => {
    const sheet = new StreamedSheet();
    expect(sheet.addColumns(chunkOf([]))).toBeUndefined();
    expect(sheet.count).toBe(0);
  });
});
