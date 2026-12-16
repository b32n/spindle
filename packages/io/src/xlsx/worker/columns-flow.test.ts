import type { ColumnChunk } from '@b32nio/spindle-shared';
import { ImportError } from '../../common/import-error';
import type { CellBuilder } from './assemble';
import { importXlsxInWorker, type ImportWorker } from './client';
import { PROTOCOL_VERSION, type ColumnsMessage, type WorkerMessage } from './protocol';
import { serveImport, type WorkerPort } from './serve';
import { book, grid, links, merges, num, rowOf, run } from './stream-support';
import { channelWorker } from './test-support';

// The flow of the columns (L10-D2): when the worker sends them and what it falls back to, that the buffer is moved, that they count against the credit as chunks of pairs do, the patches over them, cancellation, truncation, and the protocol version.

const v = PROTOCOL_VERSION;

/** A port that records what is posted and the buffers moved with it, and acknowledges data messages unless `hold` says to wait. */
function fakePort(ack = true): { port: WorkerPort; posted: WorkerMessage[]; transfers: Array<ArrayBuffer[] | undefined>; send: (data: unknown) => void; finished: Promise<void> } {
  const posted: WorkerMessage[] = [];
  const transfers: Array<ArrayBuffer[] | undefined> = [];
  let end!: () => void;
  const finished = new Promise<void>((resolve) => (end = resolve));
  const isData = (m: WorkerMessage): boolean => m.type === 'cells' || m.type === 'columns' || m.type === 'patch';
  const port: WorkerPort = {
    onmessage: null,
    postMessage: (message, transfer) => {
      // (the message crosses as a clone that moves what `transfer` names: the worker's own buffer is detached)
      const copy = structuredClone(message, { transfer }) as WorkerMessage;
      posted.push(copy);
      transfers.push(transfer);
      if (ack && isData(copy)) {
        const chunks = posted.filter(isData).length;
        queueMicrotask(() => port.onmessage?.({ data: { v, type: 'ack', chunks } }));
      }
      if (copy.type === 'done' || copy.type === 'error') end();
    },
  };
  return { port, posted, transfers, send: (data) => port.onmessage?.({ data }), finished };
}

async function served(bytes: Uint8Array, options: Record<string, unknown>): Promise<{ posted: WorkerMessage[]; transfers: Array<ArrayBuffer[] | undefined> }> {
  const { port, posted, transfers, send, finished } = fakePort();
  serveImport(port);
  send({ v, type: 'import', bytes, options: { chunkCells: 4, ...options } });
  await finished;
  return { posted, transfers };
}

const types = (posted: WorkerMessage[]): string[] => posted.map((m) => m.type).filter((t) => t !== 'ready' && t !== 'begin');

describe('serveImport: when the cells go as columns', () => {
  it('posts columns for a plain sheet to a page that builds as it goes, the buffer moved with each message, and pairs to every other', async () => {
    const bytes = await book({ sheets: [{ data: run(9) }, { data: run(6), tail: merges('A1:B1') }] });
    const { posted, transfers } = await served(bytes, { direct: true });
    expect(types(posted)).toEqual(['plan', 'columns', 'columns', 'columns', 'plan', 'cells', 'patch', 'cells', 'sheet', 'sheet', 'done']);
    posted.forEach((m, i) => {
      if (m.type === 'columns') {
        expect(transfers[i]).toHaveLength(1);
        expect((m as ColumnsMessage).buffer.byteLength).toBe((m as ColumnsMessage).count * 27);
      } else expect(transfers[i]).toBeUndefined();
    });
    expect(posted.filter((m) => m.type === 'columns').map((m) => (m as ColumnsMessage).count)).toEqual([4, 4, 1]);
  });

  it('posts pairs when the page did not ask for a plan, whatever the sheet', async () => {
    const { posted } = await served(await book({ sheets: [{ data: run(9) }] }), {});
    expect(types(posted)).toEqual(['cells', 'cells', 'cells', 'sheet', 'done']);
  });

  it('moves the worker\'s own buffer: it is detached once the message is posted', async () => {
    const buffers: ArrayBuffer[] = [];
    const { port, send, finished } = fakePort();
    const inner = port.postMessage;
    port.postMessage = (message, transfer) => {
      if ((message as WorkerMessage).type === 'columns') buffers.push((message as ColumnsMessage).buffer);
      inner(message, transfer);
    };
    serveImport(port);
    send({ v, type: 'import', bytes: await book({ sheets: [{ data: run(5) }] }), options: { chunkCells: 4, direct: true } });
    await finished;
    expect(buffers).toHaveLength(2);
    expect(buffers.map((b) => b.byteLength)).toEqual([0, 0]);
  });

  it('sends a chunk the columns cannot carry as pairs, and the chunks around it as columns', async () => {
    const long = 'x'.repeat(2000);
    const bytes = await book({ strings: [long], sheets: [{ data: run(4) + rowOf(2, '<c r="A2" t="s"><v>0</v></c>', num(1, 1), num(1, 2), num(1, 3)) + grid(1, 4, 2) }] });
    const { posted } = await served(bytes, { direct: true });
    expect(types(posted)).toEqual(['plan', 'columns', 'strings', 'cells', 'columns', 'sheet', 'done']);
  });

  it('keeps the replacement of a cell sent already, and the links, as patches over the ordinals of the columns', async () => {
    const bytes = await book({
      sheets: [{ data: run(9) + rowOf(10, num(0, 1, 'again')), tail: links(['A1:D1', 'r:id="rId1"']), links: { rId1: 'https://example.com/a' } }],
    });
    const { posted } = await served(bytes, { direct: true });
    expect(types(posted)).toEqual(['plan', 'columns', 'columns', 'patch', 'patch', 'columns', 'sheet', 'done']);
    const patches = posted.filter((m) => m.type === 'patch') as Array<{ patch: { kind: string; entries?: Array<[number, unknown]>; ordinals?: number[] } }>;
    expect(patches[0].patch.kind).toBe('replace');
    expect(patches[0].patch.entries?.map(([o]) => o)).toEqual([1]);
    expect(patches[1].patch).toMatchObject({ kind: 'link', ordinals: [0, 1, 2, 3] });
  });

  it('posts at most `credit` data messages beyond what the page has acknowledged, columns counting as any chunk', async () => {
    const { port, posted, send } = fakePort(false);
    serveImport(port);
    send({ v, type: 'import', bytes: await book({ sheets: [{ data: run(40) }] }), options: { chunkCells: 4, direct: true, credit: 2 } });
    for (let i = 0; i < 50; i++) await new Promise((r) => setImmediate(r));
    expect(posted.filter((m) => m.type === 'columns')).toHaveLength(2);
    send({ v, type: 'ack', chunks: 1 });
    for (let i = 0; i < 50; i++) await new Promise((r) => setImmediate(r));
    expect(posted.filter((m) => m.type === 'columns')).toHaveLength(3);
  });

  it('counts the cells it posts as the reader does when a cell limit cuts a sheet in the middle of a chunk', async () => {
    const { posted } = await served(await book({ sheets: [{ data: run(40) }] }), { direct: true, limits: { maxTotalCells: 10 } });
    expect(posted.filter((m) => m.type === 'columns').map((m) => (m as ColumnsMessage).count)).toEqual([4, 4, 2]);
  });
});

describe('importXlsxInWorker with columns', () => {
  /** A builder that counts what it is given. */
  const counting = (): CellBuilder & { columns: number; cells: number } => {
    const b = {
      columns: 0,
      cells: 0,
      add: (entries: unknown[]) => ((b.cells += entries.length), undefined),
      addColumns: (chunk: ColumnChunk) => ((b.columns += chunk.count), undefined),
      replace: () => undefined,
      link: () => undefined,
    };
    return b;
  };

  it('delivers a plain sheet as columns through a real structured clone, and the buffer is moved', async () => {
    const bytes = await book({ sheets: [{ data: run(101) }] });
    const builder = counting();
    const worker = channelWorker();
    const result = await importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells: 10, cells: () => builder });
    expect(builder).toMatchObject({ columns: 101, cells: 0 });
    expect(result.sheets[0].cells.size).toBe(0);
    expect(worker.received.filter((m) => (m as { type: string }).type === 'columns')).toHaveLength(11);
  });

  it('ends the import at once when the signal fires after the first chunk of columns, and nothing later is taken', async () => {
    const bytes = await book({ sheets: [{ data: run(400) }] });
    const controller = new AbortController();
    const worker = channelWorker();
    const builder = counting();
    const error = await importXlsxInWorker(bytes, {
      createWorker: () => worker,
      chunkCells: 4,
      credit: 1,
      signal: controller.signal,
      cells: () => builder,
      onProgress: (p) => {
        if (p.phase === 'cells') controller.abort();
      },
    }).catch((e: unknown) => e);
    expect((error as ImportError).code).toBe('cancelled');
    expect(worker.terminated).toBe(1);
    const taken = builder.columns;
    await new Promise((r) => setTimeout(r, 30));
    expect(builder.columns).toBe(taken);
    expect(taken).toBeLessThan(400);
  });

  it('fails with worker-failed when the worker sends columns that break a rule, after the cells it sent before are taken', async () => {
    const bytes = await book({ sheets: [{ data: run(9) }] });
    const hostile = channelWorker((port) => {
      port.onmessage = () => {
        port.postMessage({ v, type: 'begin', sheetsTotal: 1 });
        port.postMessage({ v, type: 'plan', index: 0, plain: true });
        port.postMessage({ v, type: 'columns', index: 0, count: 1, buffer: new ArrayBuffer(3), text: '', styles: [], formats: [], links: [] });
      };
      port.postMessage({ v, type: 'ready' });
    });
    await expect(importXlsxInWorker(bytes, { createWorker: () => hostile, cells: () => counting() })).rejects.toMatchObject({ code: 'worker-failed' });
    expect(hostile.terminated).toBe(1);
  });

  it('reads a sheet of one cell, of a chunk\'s worth, and of a chunk plus one, as columns', async () => {
    for (const n of [1, 4, 5, 8, 9]) {
      const builder = counting();
      await importXlsxInWorker(await book({ sheets: [{ data: run(n) }] }), { createWorker: () => channelWorker(), chunkCells: 4, cells: () => builder });
      expect(builder.columns).toBe(n);
    }
  });
});

describe('the protocol version 4', () => {
  it('refuses a worker of protocol 3, which does not know columns', async () => {
    const stale = channelWorker((port) => {
      port.onmessage = () => port.postMessage({ v: 3, type: 'error', code: 'corrupt', message: 'x' });
      port.postMessage({ v: 3, type: 'ready' });
    });
    await expect(importXlsxInWorker(await book({ sheets: [{ data: run(3) }] }), { createWorker: () => stale, cells: () => undefined })).rejects.toMatchObject({ code: 'worker-failed' });
  });

  it('refuses the messages of a page of protocol 3 as it does any message that is not of its version', () => {
    const { port, posted, send } = fakePort();
    serveImport(port);
    send({ v: 3, type: 'import', bytes: new Uint8Array(1), options: { chunkCells: 4, direct: true } });
    expect(posted.slice(1).map((m) => [m.type, (m as { code?: string }).code])).toEqual([['error', 'corrupt']]);
  });

  it('refuses a worker that says protocol 3 in the middle of the import', async () => {
    const bytes = await book({ sheets: [{ data: run(9) }] });
    const mixed = channelWorker((port) => {
      port.onmessage = () => {
        port.postMessage({ v, type: 'begin', sheetsTotal: 1 });
        port.postMessage({ v: 3, type: 'cells', index: 0, entries: [] });
      };
      port.postMessage({ v, type: 'ready' });
    });
    await expect(importXlsxInWorker(bytes, { createWorker: () => mixed })).rejects.toMatchObject({ code: 'worker-failed' });
  });
});

describe('the worker adapter hands a transfer on', () => {
  it('has a worker port that takes a second argument', () => {
    const calls: unknown[][] = [];
    const worker: ImportWorker = { postMessage: (...args) => void calls.push(args), terminate: () => undefined, onmessage: null, onerror: null, onmessageerror: null };
    const buffer = new ArrayBuffer(1);
    worker.postMessage({}, [buffer]);
    expect(calls[0][1]).toEqual([buffer]);
  });
});
