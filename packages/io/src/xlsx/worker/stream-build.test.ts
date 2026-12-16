import { BlockedMap } from '@b32nio/spindle-shared';
import type { SpreadsheetCell, SpreadsheetLink, SpreadsheetSheet } from '@b32nio/spindle-shared/export/xlsx';
import { ImportError } from '../../common/import-error';
import { isPlainSheet } from '../read/stream-cells';
import { importXlsx } from '../reader';
import { ResultAssembler, type CellBuilder } from './assemble';
import { importXlsxInWorker } from './client';
import { CASES } from './stream-cases';
import { book, merges, run } from './stream-support';
import { PROTOCOL_VERSION, type CellsMessage, type PatchMessage, type PlanMessage, type SheetMessage, type WorkerMessage } from './protocol';
import { serveImport, type WorkerPort } from './serve';
import { channelWorker, wireProblem } from './test-support';
import { smallBook } from './test-books';

// The cells of a sheet the worker says is plain, given to a builder as they arrive (L10-C): the plan, the page's routing of chunks and patches, what a builder may refuse, and the sheets that are held as before.

const v = PROTOCOL_VERSION;

/** A builder that keeps what it is given. */
class Recorder implements CellBuilder {
  readonly keys: string[] = [];
  readonly cells = new Map<string, SpreadsheetCell>();
  readonly replaced: Array<[number, SpreadsheetCell]> = [];
  readonly linked: Array<[number, string | SpreadsheetLink]> = [];
  refuse: string | undefined;
  add(entries: Array<[string, SpreadsheetCell]>): string | undefined {
    if (this.refuse !== undefined) return this.refuse;
    for (const [key, cell] of entries) {
      this.keys.push(key);
      this.cells.set(key, cell);
    }
    return undefined;
  }
  replace(ordinal: number, cell: SpreadsheetCell): string | undefined {
    this.replaced.push([ordinal, cell]);
    this.cells.set(this.keys[ordinal], cell);
    return this.refuse === 'replace' ? 'a cell the builder will not take' : undefined;
  }
  link(ordinal: number, link: string | SpreadsheetLink): void {
    this.linked.push([ordinal, link]);
  }
}

const plan = (index: number, plain: unknown): PlanMessage => ({ v, type: 'plan', index, plain: plain as boolean });
const cells = (index: number, keys: string[]): CellsMessage => ({ v, type: 'cells', index, entries: keys.map((k) => [k, { value: k }]) });
const patch = (index: number, p: unknown): PatchMessage => ({ v, type: 'patch', index, patch: p as PatchMessage['patch'] });
const head = (index: number, cellCount: number): SheetMessage => ({ v, type: 'sheet', index, cellCount, sheet: { name: `S${index}`, cells: new Map() } as SpreadsheetSheet });

const refusal = (run: () => void): string | undefined => {
  try {
    run();
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    expect((e as ImportError).code).toBe('worker-failed');
    return (e as Error).message;
  }
  return undefined;
};

describe('isPlainSheet', () => {
  it('is true for a part with no merge, filter or array formula, and for no part', () => {
    expect(isPlainSheet(undefined)).toBe(true);
    expect(isPlainSheet('<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" location="B2"/></hyperlinks></worksheet>')).toBe(true);
    expect(isPlainSheet('')).toBe(true);
  });

  it.each([
    ['a merge', '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>'],
    ['a merge with a namespace prefix', '<x:mergeCell ref="A1:B2"/>'],
    ['a filter', '<autoFilter ref="A1:B2"/>'],
    ['an array formula', '<c r="A1"><f t="array" ref="A1:B2">C1:D2</f></c>'],
    ['an array formula in single quotes', "<c r=\"A1\"><f t='array' ref=\"A1\">1</f></c>"],
    ['a character reference that can spell any of them', '<c r="A1"><f t="&#97;rray" ref="A1:B2">1</f></c>'],
  ])('is false for %s', (_name, xml) => {
    expect(isPlainSheet(`<worksheet><sheetData/>${xml}</worksheet>`)).toBe(false);
  });
});

describe('ResultAssembler: a builder for the cells of a plain sheet', () => {
  /** An assembler for 2 sheets that gives each sheet it asks for a recorder. */
  function building(): { a: ResultAssembler; made: Recorder[] } {
    const made: Recorder[] = [];
    const a = new ResultAssembler(100, 10, () => {
      const recorder = new Recorder();
      made.push(recorder);
      return recorder;
    });
    a.begin({ v, type: 'begin', sheetsTotal: 2 });
    return { a, made };
  }

  it('gives the chunks of a plain sheet to the builder, holds none, and gives the sheet an empty map', () => {
    const { a, made } = building();
    a.plan(plan(0, true));
    a.cellsChunk(cells(0, ['0:0', '0:1']));
    a.cellsChunk(cells(0, ['1:0']));
    expect(made).toHaveLength(1);
    expect(made[0].keys).toEqual(['0:0', '0:1', '1:0']);
    a.sheet(head(0, 3));
    a.sheet(head(1, 0));
    const result = a.done({ v, type: 'done', sheets: 2, cells: 3, result: { warnings: [] } });
    expect(result.sheets[0].cells).toBeInstanceOf(BlockedMap);
    expect(result.sheets[0].cells.size).toBe(0);
    expect(a.cellsReceived).toBe(3);
  });

  it('asks for a builder once for each sheet, when its first chunk comes', () => {
    const { a, made } = building();
    a.plan(plan(0, true));
    expect(made).toHaveLength(0);
    a.cellsChunk(cells(0, ['0:0']));
    a.cellsChunk(cells(0, ['1:0']));
    a.plan(plan(1, true));
    a.cellsChunk(cells(1, ['0:0']));
    expect(made).toHaveLength(2);
  });

  it('holds a sheet the worker did not say is plain, a sheet it said nothing of, and a sheet the host gave no builder for', () => {
    const { a, made } = building();
    a.plan(plan(0, false));
    a.cellsChunk(cells(0, ['0:0']));
    a.cellsChunk(cells(1, ['0:0', '0:1']));
    expect(made).toHaveLength(0);
    a.sheet(head(0, 1));
    a.sheet(head(1, 2));
    const result = a.done({ v, type: 'done', sheets: 2, cells: 3, result: { warnings: [] } });
    expect([...result.sheets[0].cells.keys()]).toEqual(['0:0']);
    expect([...result.sheets[1].cells.keys()]).toEqual(['0:0', '0:1']);
    const none = new ResultAssembler(100, 10, () => undefined);
    none.begin({ v, type: 'begin', sheetsTotal: 1 });
    none.plan(plan(0, true));
    none.cellsChunk(cells(0, ['0:0']));
    none.sheet(head(0, 1));
    expect([...none.done({ v, type: 'done', sheets: 1, cells: 1, result: { warnings: [] } }).sheets[0].cells.keys()]).toEqual(['0:0']);
  });

  it('refuses a plan that is not one: no builder asked for, before begin, after a head, for a sheet the workbook has not, for a sheet that has cells, for one already past, not a flag', () => {
    const unasked = new ResultAssembler(100, 10);
    unasked.begin({ v, type: 'begin', sheetsTotal: 1 });
    expect(refusal(() => unasked.plan(plan(0, true)))).toContain('plan');
    const early = new ResultAssembler(100, 10, () => new Recorder());
    expect(refusal(() => early.plan(plan(0, true)))).toContain('plan');
    const { a } = building();
    expect(refusal(() => a.plan(plan(2, true)))).toContain('plan');
    expect(refusal(() => a.plan(plan(-1, true)))).toContain('plan');
    expect(refusal(() => a.plan(plan(0, 'yes')))).toContain('plan');
    a.cellsChunk(cells(1, ['0:0']));
    expect(refusal(() => a.plan(plan(0, true)))).toContain('plan');
    expect(refusal(() => a.plan(plan(1, true)))).toContain('plan');
    const heads = building();
    heads.a.cellsChunk(cells(0, ['0:0']));
    heads.a.sheet(head(0, 1));
    expect(refusal(() => heads.a.plan(plan(1, true)))).toContain('plan');
  });

  it('counts the cells of a builder against the cell limit and against the cells the head declares', () => {
    const small = new ResultAssembler(2, 10, () => new Recorder());
    small.begin({ v, type: 'begin', sheetsTotal: 1 });
    small.plan(plan(0, true));
    small.cellsChunk(cells(0, ['0:0', '0:1']));
    expect(refusal(() => small.cellsChunk(cells(0, ['0:2'])))).toContain('limit');
    const { a } = building();
    a.plan(plan(0, true));
    a.cellsChunk(cells(0, ['0:0', '0:1']));
    expect(refusal(() => a.sheet(head(0, 3)))).toContain('declared');
    const { a: b } = building();
    b.plan(plan(0, true));
    b.cellsChunk(cells(0, ['0:0', '0:1']));
    expect(refusal(() => b.sheet(head(0, 1)))).toContain('declared');
  });

  it('refuses what the builder refuses, and does not count the cells it refused', () => {
    const { a, made } = building();
    a.plan(plan(0, true));
    a.cellsChunk(cells(0, ['0:0']));
    made[0].refuse = 'a cell whose key is not row:col';
    expect(refusal(() => a.cellsChunk(cells(0, ['x'])))).toBe('The import worker sent something unexpected (a cell whose key is not row:col).');
    expect(a.cellsReceived).toBe(1);
  });

  it('gives a replacement and a link to the builder, a cell once each, as it does a held sheet', () => {
    const { a, made } = building();
    a.plan(plan(0, true));
    a.cellsChunk(cells(0, ['0:0', '0:1', '0:2']));
    a.patch(patch(0, { kind: 'replace', entries: [[1, { value: 'new' }]] }));
    a.patch(patch(0, { kind: 'link', ordinals: [0, 2], values: ['https://a/', { url: 'https://b/' }] }));
    expect(made[0].replaced).toEqual([[1, { value: 'new' }]]);
    expect(made[0].linked).toEqual([[0, 'https://a/'], [2, { url: 'https://b/' }]]);
    expect(refusal(() => a.patch(patch(0, { kind: 'replace', entries: [[1, { value: 'again' }]] })))).toContain('twice');
    expect(refusal(() => a.patch(patch(0, { kind: 'link', ordinals: [2], values: ['https://c/'] })))).toContain('twice');
    expect(refusal(() => a.patch(patch(0, { kind: 'replace', entries: [[3, { value: 'outside' }]] })))).toContain('not valid');
    a.sheet(head(0, 3));
    a.sheet(head(1, 0));
    expect(a.done({ v, type: 'done', sheets: 2, cells: 3, result: { warnings: [] } }).sheets[0].cells.size).toBe(0);
  });

  it('refuses a replacement the builder refuses, and a drop: nothing is held to take cells out of', () => {
    const { a, made } = building();
    a.plan(plan(0, true));
    a.cellsChunk(cells(0, ['0:0', '0:1']));
    made[0].refuse = 'replace';
    expect(refusal(() => a.patch(patch(0, { kind: 'replace', entries: [[0, { value: 'x' }]] })))).toContain('will not take');
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: [1] })))).toContain('drops cells');
    // (a drop that is not valid is refused as before)
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: 'all' })))).toContain('not valid');
    expect(refusal(() => a.patch(patch(0, { kind: 'drop', ordinals: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10] })))).toContain('more entries');
  });
});

/** A port like `serve.test.ts`'s: records what is posted, acknowledges each `cells` message. */
function fakePort(): { port: WorkerPort; posted: WorkerMessage[]; send: (data: unknown) => void; finished: Promise<void> } {
  const posted: WorkerMessage[] = [];
  let end!: () => void;
  const finished = new Promise<void>((resolve) => (end = resolve));
  const port: WorkerPort = {
    onmessage: null,
    postMessage: (message) => {
      const copy = structuredClone(message) as WorkerMessage;
      posted.push(copy);
      if (copy.type === 'cells' || copy.type === 'columns' || copy.type === 'patch') {
        const chunks = posted.filter((m) => m.type === 'cells' || m.type === 'columns' || m.type === 'patch').length;
        queueMicrotask(() => port.onmessage?.({ data: { v, type: 'ack', chunks } }));
      }
      if (copy.type === 'done' || copy.type === 'error') end();
    },
  };
  return { port, posted, send: (data) => port.onmessage?.({ data }), finished };
}

describe('serveImport: the plan of each sheet', () => {
  const served = async (bytes: Uint8Array, options: Record<string, unknown>): Promise<WorkerMessage[]> => {
    const { port, posted, send, finished } = fakePort();
    serveImport(port);
    send({ v, type: 'import', bytes, options: { chunkCells: 4, ...options } });
    await finished;
    for (const message of posted) expect(wireProblem(message)).toBeUndefined();
    return posted;
  };

  it('posts, when the request asks for it, one plan before the first chunk of each sheet, saying whether the sheet is plain', async () => {
    const bytes = await book({ sheets: [{ data: run(9) }, { data: run(6), tail: merges('A1:B1') }, { data: run(3) }] });
    const posted = await served(bytes, { direct: true });
    // (the cells of a plain sheet go as columns, those of the sheet with a merge as pairs)
    const order = posted.filter((m) => m.type === 'plan' || m.type === 'cells' || m.type === 'columns').map((m) => (m.type === 'plan' ? `plan ${(m as PlanMessage).index} ${(m as PlanMessage).plain}` : `${m.type} ${(m as CellsMessage).index}`));
    expect(order).toEqual(['plan 0 true', 'columns 0', 'columns 0', 'columns 0', 'plan 1 false', 'cells 1', 'cells 1', 'plan 2 true', 'columns 2']);
  });

  it('posts none when the request does not ask', async () => {
    const posted = await served(await smallBook(2, 4), {});
    expect(posted.filter((m) => m.type === 'plan')).toEqual([]);
    expect(posted.filter((m) => m.type === 'cells').length).toBeGreaterThan(0);
  });

  it('posts none for a sheet with no chunk (empty, or read after the cell limit was spent), and the sheet after it is planned under its own place', async () => {
    const bytes = await book({ sheets: [{ data: run(7) }, { data: run(9) }, { data: run(2) }] });
    const posted = await served(bytes, { direct: true, limits: { maxTotalCells: 7 } });
    expect(posted.filter((m) => m.type === 'plan').map((m) => (m as PlanMessage).index)).toEqual([0]);
    const empty = await served(await book({ sheets: [{ data: '' }, { data: run(2) }] }), { direct: true });
    expect(empty.filter((m) => m.type === 'plan')).toEqual([{ v, type: 'plan', index: 1, plain: true }]);
  });

  it('is the plan the reader gives for the named packages: plain when nothing after the cells changes which cells there are', async () => {
    for (const name of ['no cells', 'many chunks', 'merge over cells already sent', 'filters, rules and validations after the cells', 'links over cells already sent', 'a cell sent already, again']) {
      const posted = await served(await book(CASES[name].spec), { direct: true });
      const plans = posted.filter((m) => m.type === 'plan') as PlanMessage[];
      const expected = !(name.startsWith('merge') || name.startsWith('filters'));
      expect({ name, plain: plans.map((p) => p.plain) }).toEqual({ name, plain: name === 'no cells' ? [] : [expected] });
    }
  }, 60_000);
});

describe('importXlsxInWorker: the cells of a plain sheet go to the builder', () => {
  /** The reader's own cells of every sheet of the package, as `[key, cell]` lists. */
  const readerCells = async (bytes: Uint8Array, options?: Record<string, unknown>): Promise<Array<Array<[string, SpreadsheetCell]>>> => (await importXlsx(bytes, options)).sheets.map((s) => [...s.cells]);

  it('gives the builder the cells the calling thread reads, in order, and leaves the sheets of the result with no cells', async () => {
    const bytes = await smallBook(2, 40);
    const made: Recorder[] = [];
    const result = await importXlsxInWorker(bytes, {
      createWorker: () => channelWorker(),
      chunkCells: 7,
      cells: () => {
        made.push(new Recorder());
        return made[made.length - 1];
      },
    });
    // (as far as a builder reads a cell: the columns carry the value, formula, style, number format and link, not the `sharedString` of the reader's own cell)
    const asRead = (await readerCells(bytes)).map((list) => list.map(([key, c]) => [key, { value: c.value, ...(c.formula ? { formula: c.formula } : {}), ...(c.style ? { style: c.style } : {}), ...(c.numberFormat ? { numberFormat: c.numberFormat } : {}), ...(c.hyperlink !== undefined ? { hyperlink: c.hyperlink } : {}) }]));
    expect(made.map((r) => [...r.cells])).toEqual(asRead);
    expect(result.sheets.map((s) => s.cells.size)).toEqual([0, 0]);
    expect(made.map((r) => r.keys.length)).toEqual((await readerCells(bytes)).map((list) => list.length));
  });

  it('holds the sheets the builder is not given: one with a merge, one the host does not build, and every sheet when no builder is offered', async () => {
    const bytes = await book({ sheets: [{ data: run(9) }, { data: run(9), tail: merges('A1:B2') }, { data: run(5) }] });
    const asked: number[] = [];
    const result = await importXlsxInWorker(bytes, {
      createWorker: () => channelWorker(),
      chunkCells: 4,
      cells: (index) => {
        asked.push(index);
        return index === 2 ? undefined : new Recorder();
      },
    });
    expect(asked).toEqual([0, 2]);
    const direct = await importXlsx(bytes);
    expect(result.sheets.map((s) => s.cells.size)).toEqual([0, direct.sheets[1].cells.size, 5]);
    const plain = await importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells: 4 });
    expect(plain.sheets.map((s) => s.cells.size)).toEqual(direct.sheets.map((s) => s.cells.size));
  });

  it('applies the replacement of a cell sent twice and the links of a plain sheet through the builder', async () => {
    const bytes = await book({ sheets: [{ data: run(9) + '<row r="10"><c r="A1"><v>again</v></c></row>', tail: '<hyperlinks><hyperlink ref="A1:D1" r:id="rId1"/></hyperlinks>', links: { rId1: 'https://example.com/a' } }] });
    const made = new Recorder();
    await importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells: 4, cells: () => made });
    const direct = (await importXlsx(bytes)).sheets[0];
    expect(made.replaced.map(([ordinal, cell]) => [ordinal, cell.value])).toEqual([[0, 'again']]);
    expect(made.linked.map(([ordinal]) => ordinal)).toEqual([0, 1, 2, 3]);
    expect(made.cells.size).toBe(direct.cells.size);
  });

  it('fails with worker-failed when the builder refuses what it is given', async () => {
    const bytes = await smallBook(1, 10);
    const refusing = new Recorder();
    refusing.refuse = 'a cell whose key is not row:col';
    await expect(importXlsxInWorker(bytes, { createWorker: () => channelWorker(), chunkCells: 4, cells: () => refusing })).rejects.toMatchObject({ code: 'worker-failed' });
  });

  it('asks the worker for the plans only when it has a builder to give them to', async () => {
    const bytes = await smallBook(1, 3);
    const asked = channelWorker();
    await importXlsxInWorker(bytes, { createWorker: () => asked, cells: () => new Recorder() });
    expect((asked.sent[0] as { options: { direct?: boolean } }).options.direct).toBe(true);
    const plain = channelWorker();
    await importXlsxInWorker(bytes, { createWorker: () => plain });
    expect((plain.sent[0] as { options: { direct?: boolean } }).options.direct).toBeUndefined();
  });

  it('refuses a worker of protocol 2, which does not say what it will patch', async () => {
    const bytes = await smallBook(1, 3);
    const stale = channelWorker((port) => {
      port.onmessage = () => port.postMessage({ v: 2, type: 'error', code: 'corrupt', message: 'x' });
      port.postMessage({ v: 2, type: 'ready' });
    });
    await expect(importXlsxInWorker(bytes, { createWorker: () => stale })).rejects.toMatchObject({ code: 'worker-failed' });
  });
});
