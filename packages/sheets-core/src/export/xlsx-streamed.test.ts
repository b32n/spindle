import * as io from '@b32nio/spindle-io/xlsx';
import type { ImportWorker } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetCell } from '@b32nio/spindle-shared/export/xlsx';
import { book, merges, run } from '../../../io/src/xlsx/worker/stream-support';
import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import { MAX_FORMULA_LENGTH } from '../formula-parser/parser';
import { FormatPool } from '../format-pool';
import { SLICE_CELLS, runPaced } from '../slices';
import { StylePool } from '../style-pool';
import { WorkbookImpl } from '../workbook';
import { importFromXlsx } from './xlsx';
import { importWorkerHooks } from './xlsx-import-worker';
import { StreamedSheet, type FinishContext, type Finished } from './xlsx-streamed';
import { StyleImport } from './xlsx-style';

// The cells of a plain sheet built into the model as they arrive (`StreamedSheet`): what it refuses, what it keeps of each cell until the sheet is whole, and what `finish` makes of them.

const cell = (value: SpreadsheetCell['value'], extra: Partial<SpreadsheetCell> = {}): SpreadsheetCell => ({ value, ...extra });
const BOLD = { bold: true };
const RED = { fontColor: '#ff0000' };
const KG = { code: '0.00" kg"' };

const context = (over: Partial<FinishContext> = {}): FinishContext & { pools: { styles: StylePool; formats: FormatPool } } => {
  const pools = { styles: new StylePool(), formats: new FormatPool() };
  return { styles: new StyleImport(pools.styles, pools.formats), fromFile: (f) => f, usable: new Set(), multi: new Set(), meter: { done: 0 }, pools, ...over };
};

const finished = async (sheet: StreamedSheet, ctx = context()): Promise<Finished> =>
  runPaced(sheet.finish(ctx), { sliceMs: 1e9, now: () => 0, pause: async () => undefined });

describe('StreamedSheet: what is given', () => {
  it('puts each cell in the store at once, under the ids of its row and column, in the order it came', () => {
    const sheet = new StreamedSheet();
    expect(sheet.add([['0:0', cell(1)], ['0:3', cell('a')], ['5:0', cell(true)]])).toBeUndefined();
    expect(sheet.add([['5:1', cell(null)]])).toBeUndefined();
    expect(sheet.count).toBe(4);
    expect([...sheet.sheet.cells.values()].map((c) => c.value)).toEqual([1, 'a', true, null]);
    expect([...sheet.sheet.entries()].map(([row, col]) => [row, col])).toEqual([[0, 0], [0, 3], [5, 0], [5, 1]]);
    expect([sheet.maxRow, sheet.maxCol]).toEqual([5, 3]);
    // one id for a row and one for a column, however many cells use it
    expect(sheet.sheet.getRowId(0)).toBe(sheet.sheet.getRowId(0));
    expect(sheet.sheet.getRowId(1)).toBeUndefined();
    expect(sheet.sheet.getColId(0)).toBeDefined();
  });

  it('refuses a key that is not plain digits, a colon and plain digits', () => {
    for (const key of ['', ':', '1', '1:', ':1', 'a:1', '1:b', '1:2:3', '01:2', '1:02', '-1:2', '1:-2', '1e3:2', '1.5:2', '1234567890123456:1', '1:1234567890123456', ' 1:2']) {
      const sheet = new StreamedSheet();
      expect({ key, refused: sheet.add([[key, cell(1)]]) }).toEqual({ key, refused: 'a cell whose key is not row:col' });
      expect(sheet.count).toBe(0);
    }
    const sheet = new StreamedSheet();
    expect(sheet.add([['0:0', cell(1)], ['123456789012345:123456789012345', cell(2)]])).toBeUndefined();
    expect([sheet.maxRow, sheet.maxCol]).toEqual([123456789012345, 123456789012345]);
  });

  it('refuses a cell sent twice, an array formula, and says which cell it stopped at', () => {
    const twice = new StreamedSheet();
    expect(twice.add([['0:0', cell(1)], ['0:1', cell(2)]])).toBeUndefined();
    expect(twice.add([['0:1', cell(3)]])).toBe('a cell sent twice');
    const array = new StreamedSheet();
    expect(array.add([['0:0', cell(1, { formula: 'A1', formulaInfo: { type: 'array', ref: 'A1:B2' } })]])).toBe('an array formula in a sheet said to have none');
    expect(new StreamedSheet().add([['0:0', cell(1, { formula: 'A1', formulaInfo: { type: 'shared', si: 0 } })]])).toBeUndefined();
    expect(new StreamedSheet().add([['0:0', cell(1, { formula: 'A1', formulaInfo: { type: 'dataTable' } })]])).toBeUndefined();
  });

  it('keeps the value, the text of a formula and a link that passes the editor\'s rules, in the order a converted cell has them', () => {
    const sheet = new StreamedSheet();
    sheet.add([
      ['0:0', cell(1, { formula: 'B1+1', hyperlink: 'https://example.com/' })],
      ['0:1', cell(2, { hyperlink: 'javascript:alert(1)' })],
      ['0:2', cell(3, { hyperlink: { location: 'S1!A1', tooltip: 't' } })],
      ['0:3', cell(4, { formula: '' })],
    ]);
    const cells = [...sheet.sheet.cells.values()];
    expect(cells.map((c) => Object.keys(c))).toEqual([['value', 'formula', 'hyperlink'], ['value'], ['value', 'hyperlink'], ['value']]);
    expect(cells[2].hyperlink).toEqual({ location: 'S1!A1', tooltip: 't' });
  });
});

describe('StreamedSheet: what the patches do', () => {
  it('replaces a cell where it is, whichever it was, and the formats of the new cell are the cell\'s', async () => {
    const sheet = new StreamedSheet();
    sheet.add([['0:0', cell(1, { style: BOLD })], ['0:1', cell(2, { formula: 'A1' })], ['1:0', cell(3)]]);
    expect(sheet.replace(0, cell('new'))).toBeUndefined();
    expect(sheet.replace(1, cell(5, { numberFormat: KG }))).toBeUndefined();
    expect(sheet.replace(2, cell(6, { style: RED }))).toBeUndefined();
    expect([...sheet.sheet.cells.values()].map((c) => c.value)).toEqual(['new', 5, 6]);
    expect(sheet.count).toBe(3);
    const ctx = context();
    await finished(sheet, ctx);
    // (the bold style of the cell that was replaced is in no pool; the red one is the only style, the kg format the only format)
    expect([...ctx.pools.styles.getAllStyles().values()]).toEqual([{ fontColor: '#ff0000' }]);
    expect(ctx.pools.formats.size()).toBe(1);
    expect([...sheet.sheet.cells.values()].map((c) => [c.formula, c.styleId, c.formatId])).toEqual([[undefined, undefined, undefined], [undefined, undefined, 'format_1'], [undefined, 'style_1', undefined]]);
  });

  it('replaces the formats of a cell when the first cells had none and when the new cell has none', async () => {
    const first = new StreamedSheet();
    first.add([['0:0', cell(1)], ['0:1', cell(2)]]);
    first.replace(1, cell(3, { style: BOLD, numberFormat: KG }));
    const a = context();
    await finished(first, a);
    expect([...first.sheet.cells.values()].map((c) => [c.styleId, c.formatId])).toEqual([[undefined, undefined], ['style_1', 'format_1']]);
    const second = new StreamedSheet();
    second.add([['0:0', cell(1, { style: BOLD, numberFormat: KG })], ['0:1', cell(2, { style: RED })]]);
    second.replace(0, cell(9));
    second.replace(1, cell(8, { numberFormat: KG }));
    const b = context();
    await finished(second, b);
    expect([...second.sheet.cells.values()].map((c) => [c.styleId, c.formatId])).toEqual([[undefined, undefined], [undefined, 'format_1']]);
    expect(b.pools.styles.size()).toBe(0);
  });

  it('refuses a replacement that is an array formula', () => {
    const sheet = new StreamedSheet();
    sheet.add([['0:0', cell(1)]]);
    expect(sheet.replace(0, cell(1, { formula: 'A1', formulaInfo: { type: 'array', ref: 'A1' } }))).toBe('an array formula in a sheet said to have none');
  });

  it('puts a link that passes the editor\'s rules on the cell, in a copy of its own, and none that does not', () => {
    const sheet = new StreamedSheet();
    sheet.add([['0:0', cell(1)], ['0:1', cell(2)], ['0:2', cell(3, { formula: 'A1' })]]);
    const link = { url: 'https://example.com/a', tooltip: 'tip' };
    sheet.link(0, link);
    sheet.link(1, 'javascript:alert(1)');
    sheet.link(2, 'mailto:me@example.com');
    const cells = [...sheet.sheet.cells.values()];
    expect(cells[0].hyperlink).toEqual(link);
    expect(cells[0].hyperlink).not.toBe(link);
    expect(cells[1].hyperlink).toBeUndefined();
    expect(Object.keys(cells[1])).toEqual(['value']);
    expect(cells[2].hyperlink).toBe('mailto:me@example.com');
  });
});

describe('StreamedSheet: finish', () => {
  it('makes the formats of the cells in the order of the cells, a style then a number format for each, and gives every cell the id of its own', async () => {
    const sheet = new StreamedSheet();
    sheet.add([
      ['0:0', cell(1, { numberFormat: KG })],
      ['0:1', cell(2, { style: RED, numberFormat: { code: '0%' } })],
      ['0:2', cell(3, { style: BOLD })],
      ['0:3', cell(4, { style: RED })],
      ['1:0', cell(5)],
    ]);
    const ctx = context();
    await finished(sheet, ctx);
    expect([...sheet.sheet.cells.values()].map((c) => [c.styleId, c.formatId])).toEqual([
      [undefined, 'format_1'],
      ['style_1', 'format_2'],
      ['style_2', undefined],
      ['style_1', undefined],
      [undefined, undefined],
    ]);
    expect(ctx.meter.done).toBe(5);
  });

  it('leaves a cell with no format when the pools are full, as the conversion of held cells does', async () => {
    const sheet = new StreamedSheet();
    sheet.add([['0:0', cell(1, { style: BOLD })], ['0:1', cell(2, { style: RED })], ['0:2', cell(3, { style: BOLD })]]);
    const pools = { styles: new StylePool(), formats: new FormatPool() };
    const styles = new StyleImport(pools.styles, pools.formats, 1);
    await finished(sheet, { ...context(), styles });
    expect([...sheet.sheet.cells.values()].map((c) => c.styleId)).toEqual(['style_1', undefined, 'style_1']);
    expect(styles.cut.styles).toBe(1);
  });

  it('makes the formula of a cell as the model keeps it, with its link, its formats and the order of its properties', async () => {
    const sheet = new StreamedSheet();
    sheet.add([
      ['0:0', cell(1, { formula: 'B1+1', hyperlink: 'https://example.com/', style: BOLD })],
      ['0:1', cell(2, { formula: '_xlfn.NOSUCH(1)' })],
      ['0:2', cell(3)],
    ]);
    const ctx = context({ fromFile: (f) => f.replace('_xlfn.', '') });
    const out = await finished(sheet, ctx);
    const cells = [...sheet.sheet.cells.values()];
    expect(cells[0]).toEqual({ value: 1, formula: '=B1+1', hyperlink: 'https://example.com/', styleId: 'style_1' });
    expect(Object.keys(cells[0])).toEqual(['value', 'formula', 'hyperlink', 'styleId']);
    expect(cells[1]).toEqual({ value: 2, formula: '=_xlfn.NOSUCH(1)', cachedOnly: true });
    expect(Object.keys(cells[2])).toEqual(['value']);
    expect(out).toEqual({ limited: 0, named: [], cachedOnly: true });
    expect(sheet.sheet.cells.maybeFormulas).toBe(true);
    expect(sheet.sheet.cells.maybeCachedOnly).toBe(true);
  });

  it('counts a formula whose @ would pass the parser\'s limit as kept as saved, and a legacy formula that uses a name that is a range as one to hold to its saved result', async () => {
    const sheet = new StreamedSheet();
    sheet.add([['2:3', cell(5, { formula: 'ROUND(Col,0)' })], ['3:3', cell(6, { formula: 'Ten*2' })], ['4:3', cell(null, { formula: 'Col+1' })]]);
    const out = await finished(sheet, context({ multi: new Set(['COL']), usable: new Set(['COL', 'TEN']) }));
    expect(out.named).toEqual([{ row: 2, col: 3, formula: '=ROUND(Col,0)', saved: 5 }]);
    expect(out.limited).toBe(0);
    const long = new StreamedSheet();
    // (one character short of the parser's limit, with a range operand the legacy rule would put an `@` before: the `@` would pass it)
    const head = 'A1:A3&"';
    const text = `${head}${'x'.repeat(MAX_FORMULA_LENGTH - 1 - head.length - 1)}"`;
    expect(text.length).toBe(MAX_FORMULA_LENGTH - 1);
    long.add([['0:0', cell(1, { formula: text, hyperlink: 'https://example.com/' })]]);
    const over = await finished(long, context());
    expect(over.limited).toBe(1);
    expect(over.cachedOnly).toBe(true);
    expect([...long.sheet.cells.values()][0].cachedOnly).toBe(true);
    // (a formula kept as saved has its link after the mark, as a converted cell has them)
    expect(Object.keys([...long.sheet.cells.values()][0])).toEqual(['value', 'formula', 'cachedOnly', 'hyperlink']);
    expect([...long.sheet.cells.values()][0].formula).toBe(`=${text}`);
  });

  it('gives the page back at the end of every slice of SLICE_CELLS weight, a formula weighing 16', async () => {
    const sheet = new StreamedSheet();
    const entries: Array<[string, SpreadsheetCell]> = [];
    for (let i = 0; i < 2 * SLICE_CELLS + 10; i++) entries.push([`${i}:0`, cell(i)]);
    sheet.add(entries);
    let slices = 0;
    const steps = sheet.finish(context());
    for (let step = steps.next(); !step.done; step = steps.next()) slices++;
    expect(slices).toBe(2);
    const formulas = new StreamedSheet();
    const rows: Array<[string, SpreadsheetCell]> = [];
    for (let i = 0; i < 4 * (SLICE_CELLS / 16); i++) rows.push([`${i}:0`, cell(i, { formula: 'A1' })]);
    formulas.add(rows);
    let pauses = 0;
    for (const steps2 = formulas.finish(context()), at = { step: steps2.next() }; !at.step.done; at.step = steps2.next()) pauses++;
    expect(pauses).toBe(4);
  });
});

describe('the open of a sheet the worker called plain', () => {
  /** A worker that says every sheet is plain. */
  const lying = (): ImportWorker => {
    const inner = channelWorker((port) => io.serveImport(port, importWorkerHooks(io)));
    return {
      postMessage: (message, transfer) => inner.postMessage(message, transfer),
      terminate: () => inner.terminate(),
      get onmessage() {
        return inner.onmessage;
      },
      set onmessage(next) {
        inner.onmessage = next === null ? null : (e) => next({ data: (e.data as { type: string }).type === 'plan' ? { ...(e.data as object), plain: true } : e.data });
      },
      onerror: null,
      onmessageerror: null,
    };
  };
  const open = (bytes: Uint8Array): Promise<unknown> => importFromXlsx(bytes, new WorkbookImpl('w', 'W'), { createWorker: lying, chunkCells: 4, sliceMs: 0 });

  it('refuses a sheet with a merge or a filter that the worker said was plain: it would build cells the merge drops', async () => {
    const withMerge = await book({ sheets: [{ data: run(9), tail: merges('Z50:AA60') }] });
    await expect(open(withMerge)).rejects.toMatchObject({ code: 'worker-failed', message: expect.stringContaining('merge or a filter') });
    const withFilter = await book({ sheets: [{ data: run(9), tail: '<autoFilter ref="A1:D3"/>' }] });
    await expect(open(withFilter)).rejects.toMatchObject({ code: 'worker-failed', message: expect.stringContaining('merge or a filter') });
  });

  it('refuses a sheet whose merge drops cells that were said to be plain (the patch is refused)', async () => {
    const dropping = await book({ sheets: [{ data: run(40), tail: merges('A1:B6') }] });
    await expect(open(dropping)).rejects.toMatchObject({ code: 'worker-failed' });
  });
});
