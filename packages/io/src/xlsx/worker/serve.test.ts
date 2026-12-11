import { importXlsx } from '../reader';
import { PROTOCOL_VERSION, type WorkerMessage } from './protocol';
import { serveImport, type WorkerPort } from './serve';
import { digestOf, wireProblem } from './test-support';
import { smallBook } from './test-books';
import { ResultAssembler } from './assemble';

const v = PROTOCOL_VERSION;

/** A port that records what the served side posts, acknowledges each `cells` message as a page would (unless `ack` is false), and resolves `finished` at `done` or `error`. */
function fakePort(ack = true): { port: WorkerPort; posted: WorkerMessage[]; send: (data: unknown) => void; finished: Promise<void>; done: Promise<void> } {
  const posted: WorkerMessage[] = [];
  let end!: () => void;
  let ended!: () => void;
  const finished = new Promise<void>((resolve) => (end = resolve));
  const done = new Promise<void>((resolve) => (ended = resolve));
  const port: WorkerPort = {
    onmessage: null,
    postMessage: (message) => {
      // what a real port does: the message is copied when it is posted
      const copy = structuredClone(message) as WorkerMessage;
      posted.push(copy);
      if (ack && copy.type === 'cells') {
        const chunks = posted.filter((m) => m.type === 'cells').length;
        queueMicrotask(() => port.onmessage?.({ data: { v, type: 'ack', chunks } }));
      }
      if (copy.type === 'done' || copy.type === 'error') end();
      if (copy.type === 'done') ended();
    },
  };
  return { port, posted, send: (data) => port.onmessage?.({ data }), finished, done };
}

describe('serveImport', () => {
  it('says ready first, then reads a file into begin, sheet and cells messages and ends with done', async () => {
    const bytes = await smallBook(2, 4);
    const { port, posted, send, finished } = fakePort();
    serveImport(port);
    expect(posted).toEqual([{ v, type: 'ready', scan: false }]);
    send({ v, type: 'import', bytes, options: { chunkCells: 5 } });
    await finished;
    const kinds = posted.map((m) => m.type);
    expect(kinds[0]).toBe('ready');
    expect(kinds[1]).toBe('begin');
    // 12 cells a sheet in chunks of 5: 5, 5, 2; the heads of the sheets come when all is read
    expect(kinds.slice(2)).toEqual(['cells', 'cells', 'cells', 'cells', 'cells', 'cells', 'sheet', 'sheet', 'done']);
    const sizes = posted.filter((m) => m.type === 'cells').map((m) => (m as { entries: unknown[] }).entries.length);
    expect(sizes).toEqual([5, 5, 2, 5, 5, 2]);
    const done = posted[posted.length - 1];
    expect(done).toMatchObject({ type: 'done', sheets: 2, cells: 24 });
    // every message is plain structured-cloneable data
    for (const message of posted) expect(wireProblem(message)).toBeUndefined();
    // the head of a sheet carries no cells
    expect((posted[8] as { sheet: { cells: Map<string, unknown> } }).sheet.cells.size).toBe(0);
    expect(posted[8]).toMatchObject({ index: 0, cellCount: 12 });
    expect(posted[9]).toMatchObject({ index: 1, cellCount: 12 });
  });

  it('delivers exactly what importXlsx returns', async () => {
    const bytes = await smallBook(3, 7);
    const { port, posted, send, finished } = fakePort();
    serveImport(port);
    send({ v, type: 'import', bytes, options: { chunkCells: 4 } });
    await finished;
    const assembler = new ResultAssembler(1000);
    let result;
    for (const m of posted) {
      if (m.type === 'begin') assembler.begin(m);
      else if (m.type === 'sheet') assembler.sheet(m);
      else if (m.type === 'cells') assembler.cellsChunk(m);
      else if (m.type === 'done') result = assembler.done(m);
    }
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
  });

  it('puts a sheet with no cells in one message and an exact multiple of the chunk size in whole chunks only', async () => {
    const { port, posted, send, finished } = fakePort();
    serveImport(port);
    send({ v, type: 'import', bytes: await smallBook(1, 2), options: { chunkCells: 3 } });
    await finished;
    // 6 cells in chunks of 3: two chunks, no empty third
    expect(posted.filter((m) => m.type === 'cells').map((m) => (m as { entries: unknown[] }).entries.length)).toEqual([3, 3]);
  });

  it('applies the limits and the memory budget of the request, and reports what they cut', async () => {
    const { port, posted, send, finished } = fakePort();
    serveImport(port);
    send({ v, type: 'import', bytes: await smallBook(1, 10), options: { chunkCells: 100, memoryBudget: 512 * 4 } });
    await finished;
    const done = posted[posted.length - 1];
    expect(done).toMatchObject({ type: 'done', cells: 4 });
    const loss = (done as { result: { limitLoss: Array<{ id: string; effect: string }> } }).result.limitLoss;
    expect(loss[0].id).toBe('xlsx.package.sizeLimit');
    expect(loss[0].effect).toContain('memoryBudget');
  });

  it('answers a request that is not an import request, or is for a second file, with an error and keeps serving', async () => {
    const { port, posted, send } = fakePort();
    serveImport(port);
    send(null);
    send({ v: 2, type: 'import' });
    send({ v, type: 'import' });
    send({ v, type: 'import', bytes: 'not bytes' });
    send({ v, type: 'cancel', bytes: new Uint8Array(1) });
    expect(posted.slice(1).map((m) => m.type)).toEqual(['error', 'error', 'error', 'error', 'error']);
    expect((posted[1] as { code: string }).code).toBe('corrupt');
  });

  it('refuses a second file while the first is read', async () => {
    const bytes = await smallBook(1, 2);
    const { port, posted, send, done } = fakePort();
    serveImport(port);
    send({ v, type: 'import', bytes, options: { chunkCells: 10 } });
    send({ v, type: 'import', bytes, options: { chunkCells: 10 } });
    await done;
    expect(posted.filter((m) => m.type === 'error')).toHaveLength(1);
    expect(posted.filter((m) => m.type === 'done')).toHaveLength(1);
  });

  it('reports the reader\'s own refusal with its code (never throws)', async () => {
    const { port, posted, send, finished } = fakePort();
    serveImport(port);
    send({ v, type: 'import', bytes: new Uint8Array([1, 2, 3, 4]), options: { chunkCells: 10 } });
    await finished;
    expect(posted[posted.length - 1]).toMatchObject({ type: 'error', code: 'not-a-package' });
  });

  it('treats options that are missing or not an object as the defaults', async () => {
    for (const options of [undefined, null, 'x', {}]) {
      const { port, posted, send, finished } = fakePort();
      serveImport(port);
      send({ v, type: 'import', bytes: await smallBook(1, 1), options });
      await finished;
      expect(posted[posted.length - 1]).toMatchObject({ type: 'done', cells: 3 });
    }
  });

  it('answers a failure to post (a sink that throws) with an error', async () => {
    const posted: WorkerMessage[] = [];
    let end!: () => void;
    const finished = new Promise<void>((resolve) => (end = resolve));
    const port: WorkerPort = {
      onmessage: null,
      postMessage: (message) => {
        const m = message as WorkerMessage;
        if (m.type === 'cells') throw new Error('DataCloneError: nope');
        posted.push(m);
        if (m.type === 'error') end();
      },
    };
    serveImport(port);
    port.onmessage?.({ data: { v, type: 'import', bytes: await smallBook(1, 3), options: { chunkCells: 2 } } });
    await finished;
    expect(posted[posted.length - 1]).toMatchObject({ type: 'error', code: 'corrupt' });
    expect((posted[posted.length - 1] as { message: string }).message).toContain('nope');
  });

  it('posts at most `credit` chunks ahead of what the page has acknowledged, and goes on as acknowledgements arrive', async () => {
    const { port, posted, send, finished } = fakePort(false);
    serveImport(port);
    // 30 cells in chunks of 3 (10 chunks), credit 2
    send({ v, type: 'import', bytes: await smallBook(1, 10), options: { chunkCells: 3, credit: 2 } });
    const chunks = (): number => posted.filter((m) => m.type === 'cells').length;
    for (let i = 0; i < 50 && chunks() < 2; i++) await new Promise((resolve) => setTimeout(resolve, 10));
    await new Promise((resolve) => setTimeout(resolve, 100));
    expect(chunks()).toBe(2);
    // an acknowledgement that is not a number, or goes down, changes nothing
    send({ v, type: 'ack', chunks: 'many' });
    send({ v, type: 'ack', chunks: 0 });
    await new Promise((resolve) => setTimeout(resolve, 50));
    expect(chunks()).toBe(2);
    send({ v, type: 'ack', chunks: 1 });
    for (let i = 0; i < 50 && chunks() < 3; i++) await new Promise((resolve) => setTimeout(resolve, 10));
    expect(chunks()).toBe(3);
    // the page takes the rest
    for (let acked = 2; posted[posted.length - 1].type !== 'done'; acked++) {
      send({ v, type: 'ack', chunks: acked });
      await new Promise((resolve) => setTimeout(resolve, 5));
    }
    await finished;
    expect(chunks()).toBe(10);
  });

  it('runs the host\'s loss scan first when the request asks for it, posts its progress and its report, and holds for `go` when told to', async () => {
    const bytes = await smallBook(1, 2);
    const report = { format: 'xlsx' as const, items: [{ id: 'x', label: 'a thing', count: 1, effect: 'lost' }] };
    const seen: Uint8Array[] = [];
    const { port, posted, send, finished } = fakePort();
    serveImport(port, {
      scan: async (given, progress) => {
        seen.push(given);
        progress(0, 1);
        progress(1, 1);
        return report;
      },
    });
    expect(posted[0]).toEqual({ v, type: 'ready', scan: true });
    send({ v, type: 'import', bytes, options: { chunkCells: 10, scan: true, hold: true } });
    for (let i = 0; i < 100 && !posted.some((m) => m.type === 'loss'); i++) await new Promise((resolve) => setTimeout(resolve, 10));
    await new Promise((resolve) => setTimeout(resolve, 100));
    // held: nothing is read until `go`
    expect(posted.map((m) => m.type)).toEqual(['ready', 'scan', 'scan', 'loss']);
    expect(posted[1]).toEqual({ v, type: 'scan', sheetsDone: 0, sheetsTotal: 1 });
    expect(posted[3]).toEqual({ v, type: 'loss', report });
    expect(Buffer.from(seen[0]).equals(Buffer.from(bytes))).toBe(true);
    send({ v, type: 'go' });
    await finished;
    expect(posted[posted.length - 1]).toMatchObject({ type: 'done', cells: 6 });
  });

  it('reads at once after the scan when it is not told to hold, and a `go` nobody waits for does nothing', async () => {
    const { port, posted, send, finished } = fakePort();
    serveImport(port, { scan: async () => ({ format: 'xlsx', items: [] }) });
    send({ v, type: 'go' });
    send({ v, type: 'import', bytes: await smallBook(1, 1), options: { chunkCells: 10, scan: true } });
    await finished;
    expect(posted.map((m) => m.type).slice(0, 3)).toEqual(['ready', 'loss', 'begin']);
    expect(posted[posted.length - 1]).toMatchObject({ type: 'done' });
  });

  it('does not scan when the request does not ask, or when the script has no scan: it reads', async () => {
    const scan = jest.fn(async () => ({ format: 'xlsx' as const, items: [] }));
    const asked = fakePort();
    serveImport(asked.port, { scan });
    asked.send({ v, type: 'import', bytes: await smallBook(1, 1), options: { chunkCells: 10 } });
    await asked.finished;
    expect(scan).not.toHaveBeenCalled();
    expect(asked.posted.some((m) => m.type === 'loss')).toBe(false);
    const plain = fakePort();
    serveImport(plain.port);
    plain.send({ v, type: 'import', bytes: await smallBook(1, 1), options: { chunkCells: 10, scan: true, hold: true } });
    await plain.finished;
    expect(plain.posted.some((m) => m.type === 'loss')).toBe(false);
    expect(plain.posted[plain.posted.length - 1]).toMatchObject({ type: 'done' });
  });

  it('answers a scan that throws with an error', async () => {
    const { port, posted, send, finished } = fakePort();
    serveImport(port, {
      scan: async () => {
        throw new Error('scan broke');
      },
    });
    send({ v, type: 'import', bytes: await smallBook(1, 1), options: { chunkCells: 10, scan: true } });
    await finished;
    expect(posted[posted.length - 1]).toMatchObject({ type: 'error', code: 'corrupt' });
  });

  it('leaves the style tables, the shared strings and the theme out of `done` when the request says slim, and keeps them otherwise', async () => {
    for (const slim of [true, undefined]) {
      const { port, posted, send, finished } = fakePort();
      serveImport(port);
      send({ v, type: 'import', bytes: await smallBook(1, 3), options: { chunkCells: 10, slim } });
      await finished;
      const result = (posted[posted.length - 1] as { result: Record<string, unknown> }).result;
      expect(['styles', 'sharedStrings', 'theme'].map((k) => k in result)).toEqual(slim ? [false, false, false] : [true, true, true]);
      expect(result.workbook).toBeDefined();
    }
  });
});
