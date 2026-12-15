import { ImportError } from '../../common/import-error';
import { importXlsxInto, type SheetSink } from '../reader';
import { importXlsxInWorker, type ImportWorker } from './client';
import { PROTOCOL_VERSION, type WorkerMessage } from './protocol';
import { serveImport, type WorkerPort } from './serve';
import { book, links, merges, num, rowOf, run } from './stream-support';
import { channelWorker } from './test-support';

// The flow of the streamed read: the reader waits for the sink, the worker stays within its credit and holds one chunk, an error in the middle leaves no partial result,
// a sink that fails fails the import, an abort ends it, and a worker of another protocol version is refused.

const v = PROTOCOL_VERSION;
const tick = (): Promise<void> => new Promise((resolve) => setImmediate(resolve));
/** Turns of the event loop until `ready()` holds, then a few more (so that what should not happen after it has the time to). */
async function settled(ready: () => boolean): Promise<void> {
  for (let i = 0; i < 2_000 && !ready(); i++) await tick();
  for (let i = 0; i < 30; i++) await tick();
}

describe('the reader and its stream sink', () => {
  const recording = (hold?: (what: string, n: number) => void | Promise<void>): { sink: SheetSink; log: string[] } => {
    const log: string[] = [];
    let n = 0;
    const sink: SheetSink = {
      begin: (total) => void log.push(`begin ${total}`),
      stream: {
        chunkCells: 4,
        chunk: (index, entries) => {
          log.push(`chunk ${index} ${entries.length}`);
          return hold?.('chunk', ++n);
        },
        patch: (index, patch) => {
          log.push(`patch ${index} ${patch.kind}`);
          return hold?.('patch', ++n);
        },
        end: (index, cells) => void log.push(`end ${index} ${cells}`),
      },
    };
    return { sink, log };
  };

  it('gives the cells in chunks, then patches, then the last chunk, then the count, for each sheet', async () => {
    const bytes = await book({ sheets: [{ data: run(10), tail: merges('A1:B2') }, { data: run(2) }] });
    const { sink, log } = recording();
    const result = await importXlsxInto(bytes, {}, sink);
    expect(log).toEqual(['begin 2', 'chunk 0 4', 'chunk 0 4', 'patch 0 drop', 'chunk 0 2', 'end 0 7', 'chunk 1 2', 'end 1 2']);
    // the sheets are left with an empty map
    expect(result.sheets.map((s) => s.cells.size)).toEqual([0, 0]);
  });

  it('does not read on while the sink has not taken the chunk: the cell after a chunk is read when the promise it returned is done', async () => {
    const bytes = await book({ sheets: [{ data: run(10) }] });
    const gates: Array<() => void> = [];
    const { sink, log } = recording((what) => (what === 'chunk' ? new Promise<void>((resolve) => gates.push(resolve)) : undefined));
    const finished = importXlsxInto(bytes, {}, sink);
    await settled(() => log.length >= 2);
    expect(log).toEqual(['begin 1', 'chunk 0 4']);
    gates.shift()?.();
    await settled(() => log.length >= 3);
    expect(log).toEqual(['begin 1', 'chunk 0 4', 'chunk 0 4']);
    gates.shift()?.();
    await settled(() => log.length >= 4);
    gates.shift()?.();
    await finished;
    expect(log.slice(-2)).toEqual(['chunk 0 2', 'end 0 10']);
  });

  it('reads each cell once when the stream holds back the chunk the last cell filled (the scan has ended by the time it is ready)', async () => {
    const bytes = await book({ sheets: [{ data: run(8) }] });
    const gates: Array<() => void> = [];
    const { sink, log } = recording((what) => (what === 'chunk' ? new Promise<void>((resolve) => gates.push(resolve)) : undefined));
    const finished = importXlsxInto(bytes, {}, sink);
    await settled(() => log.length >= 2);
    gates.shift()?.();
    await settled(() => log.length >= 3);
    gates.shift()?.();
    await finished;
    expect(log).toEqual(['begin 1', 'chunk 0 4', 'chunk 0 4', 'end 0 8']);
  });

  it('does not read a cell twice when the last chunk is held back: a sheet of exactly the cell limit is not cut', async () => {
    const bytes = await book({ sheets: [{ data: run(8) }] });
    const gates: Array<() => void> = [];
    const { sink, log } = recording((what) => (what === 'chunk' ? new Promise<void>((resolve) => gates.push(resolve)) : undefined));
    const finished = importXlsxInto(bytes, { limits: { maxTotalCells: 8 } }, sink);
    await settled(() => log.length >= 2);
    gates.shift()?.();
    await settled(() => log.length >= 3);
    gates.shift()?.();
    const result = await finished;
    expect(log.slice(-1)).toEqual(['end 0 8']);
    expect(result.limitLoss).toEqual([]);
    expect(result.warnings).toEqual([]);
  });

  it('waits for a patch and for the last chunk too', async () => {
    const bytes = await book({ sheets: [{ data: run(10), tail: merges('A1:B2') }] });
    const gates: Array<() => void> = [];
    const { sink, log } = recording((what, n) => (what === 'patch' || n === 4 ? new Promise<void>((resolve) => gates.push(resolve)) : undefined));
    const finished = importXlsxInto(bytes, {}, sink);
    await settled(() => log.length >= 4);
    expect(log).toEqual(['begin 1', 'chunk 0 4', 'chunk 0 4', 'patch 0 drop']);
    gates.shift()?.();
    await settled(() => log.length >= 5);
    expect(log.slice(-1)).toEqual(['chunk 0 2']);
    gates.shift()?.();
    await finished;
    expect(log.slice(-1)).toEqual(['end 0 7']);
  });

  it.each([
    ['a chunk that is refused', (what: string): Promise<void> | undefined => (what === 'chunk' ? Promise.reject(new Error('no room')) : undefined)],
    [
      'a chunk that throws',
      (what: string): undefined => {
        if (what === 'chunk') throw new Error('broken sink');
      },
    ],
    ['a patch that is refused', (what: string): Promise<void> | undefined => (what === 'patch' ? Promise.reject(new Error('no room')) : undefined)],
  ])('fails the import with the error of %s, and never calls the sink again', async (_name, hold) => {
    const bytes = await book({ sheets: [{ data: run(10), tail: merges('A1:B2') }, { data: run(3) }] });
    const { sink, log } = recording((what) => hold(what));
    const error = await importXlsxInto(bytes, {}, sink).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(ImportError);
    expect((error as ImportError).code).toBe('corrupt');
    const seen = log.length;
    await tick();
    expect(log.length).toBe(seen);
    expect(log.some((l) => l.startsWith('end') || l.includes(' 1 '))).toBe(false);
  });

  it('keeps the old whole-sheet sink working', async () => {
    const bytes = await book({ sheets: [{ data: run(6), tail: merges('A1:B2') }] });
    const got: number[] = [];
    await importXlsxInto(bytes, {}, { begin: () => undefined, cells: (_i, cells) => void got.push(cells.size) });
    expect(got).toEqual([3]);
  });
});

/** A port that records what the served side posts and lets the test decide when the page acknowledges. */
function port(): { port: WorkerPort; posted: WorkerMessage[]; send: (data: unknown) => void; finished: Promise<void> } {
  const posted: WorkerMessage[] = [];
  let end!: () => void;
  const finished = new Promise<void>((resolve) => (end = resolve));
  const p: WorkerPort = {
    onmessage: null,
    postMessage: (message) => {
      const copy = structuredClone(message) as WorkerMessage;
      posted.push(copy);
      if (copy.type === 'done' || copy.type === 'error') end();
    },
  };
  return { port: p, posted, send: (data) => p.onmessage?.({ data }), finished };
}

const dataMessages = (posted: WorkerMessage[]): number => posted.filter((m) => m.type === 'cells' || m.type === 'patch').length;

describe('the worker with a page that is slow to acknowledge', () => {
  it('posts at most `credit` cells and patch messages ahead of the acks, reads no further, and goes on with each ack', async () => {
    const bytes = await book({ sheets: [{ data: run(60), tail: merges('A1:D3') }] });
    const { port: p, posted, send, finished } = port();
    serveImport(p);
    send({ v, type: 'import', bytes, options: { chunkCells: 4, credit: 3 } });
    await settled(() => dataMessages(posted) >= 3);
    expect(dataMessages(posted)).toBe(3);
    // nothing more comes while no ack does
    await settled(() => false);
    expect(dataMessages(posted)).toBe(3);
    let acked = 0;
    let most = 0;
    while (!posted.some((m) => m.type === 'done')) {
      send({ v, type: 'ack', chunks: ++acked });
      await settled(() => dataMessages(posted) > acked || posted.some((m) => m.type === 'done'));
      most = Math.max(most, dataMessages(posted) - acked);
      expect(acked).toBeLessThanOrEqual(dataMessages(posted));
    }
    await finished;
    expect(most).toBeLessThanOrEqual(3);
    // 60 cells in chunks of 4, the merge drops 11 of the first 12 (sent: 11 ordinals are patch messages of 4, 4 and 3)
    expect(dataMessages(posted)).toBe(15 + 3);
    const kinds = posted.filter((m) => m.type === 'cells' || m.type === 'patch').map((m) => m.type);
    expect(kinds.indexOf('patch')).toBeGreaterThan(0);
  });

  it('holds one chunk of a sheet, not the sheet: while it waits, the cells it has read are the chunks posted and one more', async () => {
    const bytes = await book({ sheets: [{ data: run(400) }] });
    const { port: p, posted, send } = port();
    serveImport(p);
    send({ v, type: 'import', bytes, options: { chunkCells: 10, credit: 2 } });
    await settled(() => dataMessages(posted) >= 2);
    expect(dataMessages(posted)).toBe(2);
    const cellsPosted = posted.filter((m) => m.type === 'cells').flatMap((m) => (m as { entries: unknown[] }).entries).length;
    expect(cellsPosted).toBe(20);
  });
});

describe('an error in the middle of a streamed read', () => {
  it('fails the import and leaves no result, whatever chunks were sent', async () => {
    const bytes = await book({ sheets: [{ data: run(40), tail: merges('A1:B2') }] });
    let data = 0;
    const worker = channelWorker((p) => {
      const post = p.postMessage.bind(p);
      p.postMessage = (message) => {
        if (['cells', 'patch'].includes((message as { type: string }).type) && ++data === 3) throw new Error('the port is gone');
        post(message);
      };
      serveImport(p);
    });
    const progress: string[] = [];
    const error = await importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells: 4, onProgress: (p) => progress.push(p.phase) }).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(ImportError);
    expect(progress).not.toContain('finish');
    expect(worker.terminated).toBe(1);
  });

  it('is an error the worker reports after chunks were sent: the page rejects and the assembler result is never given', async () => {
    const bytes = await book({ sheets: [{ data: run(40) }] });
    const sentError: WorkerMessage = { v, type: 'error', code: 'corrupt', message: 'the second part is damaged' };
    const worker = channelWorker((p) => {
      serveImport({
        get onmessage() {
          return p.onmessage;
        },
        set onmessage(h) {
          p.onmessage = h;
        },
        postMessage: (m) => {
          const message = m as WorkerMessage;
          if (message.type === 'done') p.postMessage(sentError);
          else p.postMessage(m);
        },
      });
    });
    const error = await importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells: 4 }).catch((e: unknown) => e);
    expect((error as ImportError).code).toBe('corrupt');
    expect((error as ImportError).message).toBe('the second part is damaged');
  });
});

describe('cancelling a streamed read', () => {
  it('ends the import at once when the signal fires after the first chunk, and nothing the worker sends later is taken', async () => {
    const bytes = await book({ sheets: [{ data: run(400) }] });
    const controller = new AbortController();
    const worker = channelWorker();
    const phases: string[] = [];
    const error = await importXlsxInWorker(bytes, {
      createWorker: () => worker,
      chunkCells: 4,
      credit: 1,
      signal: controller.signal,
      onProgress: (p) => {
        phases.push(p.phase);
        if (p.phase === 'cells') controller.abort();
      },
    }).catch((e: unknown) => e);
    expect((error as ImportError).code).toBe('cancelled');
    expect(worker.terminated).toBe(1);
    const seen = phases.length;
    await tick();
    expect(phases.length).toBe(seen);
    expect(phases).not.toContain('finish');
  });
});

describe('the protocol version', () => {
  it('has a worker of an older version, whose first message is tagged v: 1, refused as not speaking the protocol', async () => {
    const bytes = await book({ sheets: [{ data: run(3) }] });
    const old: ImportWorker = {
      postMessage: () => undefined,
      terminate: () => undefined,
      onmessage: null,
      onerror: null,
      onmessageerror: null,
    };
    const promise = importXlsxInWorker(bytes, { createWorker: () => old });
    old.onmessage?.({ data: { v: 1, type: 'ready' } });
    const error = await promise.catch((e: unknown) => e);
    expect((error as ImportError).code).toBe('worker-failed');
    expect((error as ImportError).message).toContain('not a message of the protocol');
  });

  it('has the served side answer a request of another version as not an import request', async () => {
    const { port: p, posted, send } = port();
    serveImport(p);
    send({ v: 1, type: 'import', bytes: new Uint8Array(4), options: {} });
    expect(posted[1]).toMatchObject({ type: 'error', code: 'corrupt' });
  });
});

describe('a page that says go before the worker waits for it', () => {
  it('reads on at once: the hold is over already', async () => {
    const bytes = await book({ sheets: [{ data: run(6) }] });
    const { port: p, posted, send, finished } = port();
    serveImport(p, { scan: async () => ({ format: 'xlsx', items: [] }) });
    send({ v, type: 'go' });
    send({ v, type: 'import', bytes, options: { chunkCells: 4, scan: true, hold: true } });
    for (let i = 0; i < 2 && !posted.some((m) => m.type === 'done'); i++) {
      send({ v, type: 'go' });
      await tick();
    }
    const acks = (): void => send({ v, type: 'ack', chunks: dataMessages(posted) });
    while (!posted.some((m) => m.type === 'done')) {
      acks();
      await tick();
    }
    await finished;
    expect(posted.some((m) => m.type === 'loss')).toBe(true);
  });
});

describe('a worker that sends patches the protocol does not allow', () => {
  /** The page's outcome when the worker's `patch` messages are changed by `change` (which returns the messages to post instead). */
  async function outcomeOf(bytes: Uint8Array, change: (message: { patch: { kind: string; [key: string]: unknown } }, seen: number) => unknown[]): Promise<unknown> {
    let seen = 0;
    const worker = channelWorker((p) => {
      const post = p.postMessage.bind(p);
      p.postMessage = (message) => {
        if ((message as { type: string }).type === 'patch') for (const m of change(message as never, seen++)) post(m);
        else post(message);
      };
      serveImport(p);
    });
    return importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells: 4, credit: 100 }).catch((e: unknown) => e);
  }
  const refusedFor = (error: unknown): string => {
    expect(error).toBeInstanceOf(ImportError);
    expect((error as ImportError).code).toBe('worker-failed');
    return (error as ImportError).message;
  };

  it('passes the patches of a legitimate stream through the same hook unchanged', async () => {
    const bytes = await book({ sheets: [{ data: run(40) + rowOf(11, num(0, 1, 'again')), tail: merges('A1:D3'), links: { rId1: 'https://example.com/a' } }] });
    const result = await outcomeOf(bytes, (m) => [m]);
    expect(result).toHaveProperty('sheets');
  });

  it('refuses a patch of more entries than the chunk the page asked for: the worker is told chunkCells and the page holds it to it', async () => {
    const bytes = await book({ sheets: [{ data: run(40), tail: merges('A1:D6') }] });
    let first: { patch: { ordinals: number[] } } | undefined;
    const error = await outcomeOf(bytes, (m, n) => {
      const patch = m as unknown as { patch: { ordinals: number[] } };
      if (n === 0) {
        first = patch;
        return [];
      }
      if (n === 1) patch.patch.ordinals = [...(first as { patch: { ordinals: number[] } }).patch.ordinals, ...patch.patch.ordinals];
      return [m];
    });
    expect(refusedFor(error)).toContain('a patch with more entries than a chunk');
  });

  it('refuses a replace patch sent twice', async () => {
    const bytes = await book({ sheets: [{ data: run(20) + rowOf(6, num(0, 1, 'again')) }] });
    const error = await outcomeOf(bytes, (m) => [m, m]);
    expect(refusedFor(error)).toContain('replaces a cell twice');
  });

  it('refuses a link patch sent twice', async () => {
    const bytes = await book({ sheets: [{ data: run(20), tail: links(['A1:D3', 'r:id="rId1"']), links: { rId1: 'https://example.com/a' } }] });
    const error = await outcomeOf(bytes, (m) => [m, m]);
    expect(refusedFor(error)).toContain('links a cell twice');
  });

  it('refuses a replace patch that comes after the drops', async () => {
    const bytes = await book({ sheets: [{ data: run(20) + rowOf(6, num(0, 1, 'again')), tail: merges('A3:D4') }] });
    const kept: unknown[] = [];
    const error = await outcomeOf(bytes, (m) => {
      if (m.patch.kind === 'replace') {
        kept.push(m);
        return [];
      }
      return [m];
    });
    // (the replace is held back and sent after the drops by the last message)
    expect(kept.length).toBeGreaterThan(0);
    expect(error).toHaveProperty('sheets');
    const late = await outcomeOf(bytes, (m) => (m.patch.kind === 'drop' ? [m, ...kept] : [m]));
    expect(refusedFor(late)).toContain('may be dropped already');
  });
});
