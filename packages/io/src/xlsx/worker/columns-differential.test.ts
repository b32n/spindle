import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { columnsToEntries, type ColumnChunk } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetLink } from '@b32nio/spindle-shared/export/xlsx';
import { importXlsx } from '../reader';
import { copyOf } from '../read/stream-cells';
import type { CellBuilder } from './assemble';
import { importXlsxInWorker } from './client';
import { CASES } from './stream-cases';
import { book, grid, links, merges, num, randomBook, rowOf, run } from './stream-support';
import { digestOf, channelWorker } from './test-support';

// The columns of a plain sheet against the reader's own cells (L10-D2): every cell a builder is given as columns (and every replacement and link applied to it) is the cell the calling thread reads, as far
// as a builder reads it (value, formula, style, number format, link), for the named packages of the streaming differential and random ones, in chunks of 1 to 2,000 cells.

/** What a builder reads of a cell. */
const carried = (cell: SpreadsheetCell): SpreadsheetCell => {
  const out: SpreadsheetCell = { value: cell.value };
  if (cell.formula) out.formula = cell.formula;
  if (cell.style) out.style = cell.style;
  if (cell.numberFormat) out.numberFormat = cell.numberFormat;
  if (cell.hyperlink !== undefined) out.hyperlink = cell.hyperlink;
  return out;
};

/** A builder that keeps the cells as the page's would hold them, from columns or from pairs. */
class Oracle implements CellBuilder {
  readonly keys: string[] = [];
  readonly cells = new Map<string, SpreadsheetCell>();
  columns = 0;
  pairs = 0;
  add(entries: Array<[string, SpreadsheetCell]>): string | undefined {
    this.pairs++;
    for (const [key, cell] of entries) {
      this.keys.push(key);
      this.cells.set(key, carried(cell));
    }
    return undefined;
  }
  addColumns(chunk: ColumnChunk): string | undefined {
    this.columns++;
    for (const [key, cell] of columnsToEntries(chunk)) {
      this.keys.push(key);
      this.cells.set(key, cell);
    }
    return undefined;
  }
  replace(ordinal: number, cell: SpreadsheetCell): string | undefined {
    this.cells.set(this.keys[ordinal], carried(cell));
    return undefined;
  }
  link(ordinal: number, link: string | SpreadsheetLink): void {
    (this.cells.get(this.keys[ordinal]) as SpreadsheetCell).hyperlink = copyOf(link);
  }
}

/** The digest of what a builder holds (the cells in order) per sheet, for the sheets built, else of the cells the result holds. */
async function viaWorker(bytes: Uint8Array, options: object, chunkCells: number | undefined): Promise<{ digest: string; oracles: Oracle[] }> {
  const oracles: Oracle[] = [];
  const result = await importXlsxInWorker(bytes, { ...options, createWorker: () => channelWorker(), chunkCells, cells: (index) => (oracles[index] = new Oracle()) });
  const digest = digestOf(result.sheets.map((sheet, i) => (oracles[i]?.keys.length ? [...oracles[i].cells] : [...sheet.cells].map(([k, c]) => [k, carried(c)]))));
  return { digest, oracles };
}

async function direct(bytes: Uint8Array, options: object): Promise<string> {
  const result = await importXlsx(bytes, options);
  return digestOf(result.sheets.map((sheet) => [...sheet.cells].map(([k, c]) => [k, carried(c)])));
}

describe('the cells a builder gets as columns are the cells the calling thread reads', () => {
  const NAMES = Object.keys(CASES);
  it.each(NAMES)('%s', async (name) => {
    const bytes = await book(CASES[name].spec);
    const options = CASES[name].options ?? {};
    const expected = await direct(bytes, options);
    let columns = 0;
    for (const chunkCells of [1, 2, 3, 4, 5, undefined]) {
      const got = await viaWorker(bytes, options, chunkCells);
      expect({ chunkCells, digest: got.digest }).toEqual({ chunkCells, digest: expected });
      columns += got.oracles.reduce((n, o) => n + o.columns, 0);
      // (a builder is given pairs only when the chunk has to be: never for these packages)
      expect(got.oracles.reduce((n, o) => n + o.pairs, 0)).toBe(0);
    }
    const built = (await importXlsx(bytes, options)).sheets.some((s) => s.cells.size > 0);
    if (built && !name.includes('merge') && !name.includes('filters') && !name.includes('array') && !name.includes('shared strings')) expect(columns).toBeGreaterThan(0);
  }, 60_000);

  const SEEDS = Array.from({ length: 150 }, (_, i) => i);
  it.each(SEEDS)('a random package, seed %i', async (seed) => {
    const { bytes, options } = await randomBook(seed);
    const expected = await direct(bytes, options);
    for (const chunkCells of [1, 3, 4, undefined]) expect({ seed, chunkCells, digest: (await viaWorker(bytes, options, chunkCells)).digest }).toEqual({ seed, chunkCells, digest: expected });
  });

  it('carries formulas, links, styles, formats, errors, dates, booleans, empty styled cells and a repeated reference, in a plain sheet of many chunks', async () => {
    const strings = ['one', 'two & three'];
    const cells =
      rowOf(1, '<c r="A1" t="s"><v>0</v></c>', '<c r="B1" t="b"><v>1</v></c>', '<c r="C1" t="e"><v>#N/A</v></c>', '<c r="D1" t="d"><v>2020-02-29</v></c>', '<c r="E1" s="1"/>') +
      rowOf(2, '<c r="A2"><f>A1+1</f><v>1</v></c>', '<c r="B2" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>', '<c r="C2" t="inlineStr"><is><t>in &amp; line</t></is></c>', '<c r="D2" s="1"><v>43000</v></c>', '<c r="E2" s="2"><v>0.5</v></c>') +
      rowOf(3, '<c r="A3"><f t="shared" ref="A3:A6" si="0">A2+1</f><v>2</v></c>', '<c r="B3"><v>-0</v></c>', '<c r="C3"><v>1e300</v></c>') +
      rowOf(4, '<c r="A4"><f t="shared" si="0"/><v>3</v></c>') +
      rowOf(5, '<c r="A5"><f t="shared" si="0"/><v>4</v></c>', '<c r="B5"><v>again</v></c>') +
      rowOf(5, '<c r="B5"><v>again, replaced</v></c>');
    const bytes = await book({ strings, sheets: [{ data: cells + run(30), tail: links(['A1:C2', 'r:id="rId1"'], ['D1', 'location="S1!B2"']), links: { rId1: 'https://example.com/a' } }] });
    const expected = await direct(bytes, {});
    for (const chunkCells of [1, 2, 3, 7, undefined]) {
      const got = await viaWorker(bytes, {}, chunkCells);
      expect({ chunkCells, digest: got.digest }).toEqual({ chunkCells, digest: expected });
      expect(got.oracles[0].columns).toBeGreaterThan(0);
    }
  });

  it('falls back to pairs for a chunk with a long string only, and the other chunks are columns', async () => {
    const long = 'x'.repeat(3000);
    const bytes = await book({ strings: [long], sheets: [{ data: run(4) + rowOf(2, '<c r="A2" t="s"><v>0</v></c>', num(1, 1)) + grid(3, 4, 2) }] });
    const expected = await direct(bytes, {});
    const got = await viaWorker(bytes, {}, 2);
    expect(got.digest).toBe(expected);
    expect(got.oracles[0].pairs).toBe(1);
    expect(got.oracles[0].columns).toBeGreaterThan(3);
  });

  it('gives a builder that takes pairs only the cells as pairs, as before', async () => {
    const bytes = await book({ sheets: [{ data: run(9) }] });
    const kept: string[] = [];
    const pairs: CellBuilder = { add: (entries) => (kept.push(...entries.map(([k]) => k)), undefined), replace: () => undefined, link: () => undefined };
    await importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells: 4, cells: () => pairs });
    expect(kept).toHaveLength(9);
    expect(kept[0]).toBe('0:0');
  });

  it('keeps a sheet with a merge, among plain ones, as pairs in the result', async () => {
    const bytes = await book({ sheets: [{ data: run(6) }, { data: run(6), tail: merges('A1:B1') }] });
    const got = await viaWorker(bytes, {}, 2);
    expect(got.digest).toBe(await direct(bytes, {}));
    expect(got.oracles[0].columns).toBe(3);
    expect(got.oracles[1]).toBeUndefined();
  });
});

describe('the corpus: every package of the fixtures, in chunks of 1 and 2,000 cells', () => {
  const ROOT = resolve(__dirname, '../../../../..');
  const DIRS = ['fixtures/xlsx', 'e2e/fixtures', 'packages/io/src/xlsx/oracle'];
  const FILES = DIRS.flatMap((dir) =>
    readdirSync(resolve(ROOT, dir))
      .filter((name) => /\.(xlsx|xlsm|xls)$/.test(name))
      .map((name) => [`${dir}/${name}`, resolve(ROOT, dir, name)] as const)
  );
  let withColumns = 0;
  afterAll(() => {
    // (the files that have a plain sheet with cells really went as columns: a corpus that never did would prove nothing)
    expect(withColumns).toBeGreaterThanOrEqual(40);
  });
  it.each(FILES)('%s', async (_name, file) => {
    const bytes = new Uint8Array(readFileSync(file));
    const settled = async (fn: () => Promise<string>): Promise<string> => fn().catch((e: Error) => `refused ${(e as { code?: string }).code}`);
    const expected = await settled(() => direct(bytes, {}));
    for (const chunkCells of [1, undefined]) {
      let columns = 0;
      const got = await settled(async () => {
        const r = await viaWorker(bytes, {}, chunkCells);
        columns = r.oracles.reduce((n, o) => n + (o?.columns ?? 0), 0);
        return r.digest;
      });
      expect(got).toBe(expected);
      if (chunkCells === undefined && columns > 0) withColumns++;
    }
  }, 120_000);
});
