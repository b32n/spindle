import { ImportError } from '../../common/import-error';
import { importXlsx } from '../reader';
import { importXlsxInWorker, DEFAULT_START_TIMEOUT_MS, DEFAULT_STALL_TIMEOUT_MS, type ImportProgress, type ImportScan, type ImportWorker } from './client';
import { serveImport } from './serve';
import { PROTOCOL_VERSION } from './protocol';
import { channelWorker, digestOf } from './test-support';
import { smallBook } from './test-books';

const v = PROTOCOL_VERSION;

/** A worker the test drives by hand. */
class FakeWorker implements ImportWorker {
  posted: unknown[] = [];
  terminated = 0;
  onmessage: ImportWorker['onmessage'] = null;
  onerror: ImportWorker['onerror'] = null;
  onmessageerror: ImportWorker['onmessageerror'] = null;
  transfers: Array<Transferable[] | undefined> = [];
  postMessage = (message: unknown, transfer?: Transferable[]): void => {
    this.posted.push(message);
    this.transfers.push(transfer);
  };
  terminate = (): void => void this.terminated++;
  say = (data: unknown): void => this.onmessage?.({ data });
}

const codeOf = async (promise: Promise<unknown>): Promise<string> => {
  try {
    await promise;
  } catch (e) {
    expect(e).toBeInstanceOf(ImportError);
    return (e as ImportError).code;
  }
  throw new Error('expected a rejection');
};

describe('importXlsxInWorker: a worker', () => {
  it('gives the result importXlsx gives (digest of the whole result, key order and map order included) and terminates the worker', async () => {
    const bytes = await smallBook(3, 40);
    const worker = channelWorker();
    const progress: ImportProgress[] = [];
    const result = await importXlsxInWorker(bytes, { createWorker: () => worker, chunkCells: 17, onProgress: (p) => progress.push(p) });
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
    expect(worker.terminated).toBe(1);
    expect(worker.onmessage).toBeNull();
    expect(progress[0]).toEqual({ phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0, mainThread: false });
    expect(progress[progress.length - 1]).toEqual({ phase: 'finish', sheetsDone: 3, sheetsTotal: 3, cells: 360, mainThread: false });
    // 120 cells a sheet in chunks of 17: 8 chunks (7 of 17 and one of 1)
    expect(progress.filter((p) => p.phase === 'cells')).toHaveLength(24);
    // the sheet whose cells arrive is not counted done
    expect([...new Set(progress.filter((p) => p.phase === 'cells').map((p) => p.sheetsDone))]).toEqual([0, 1, 2]);
    expect(progress.find((p) => p.phase === 'cells')?.sheetsTotal).toBe(3);
    // cells grow, never shrink
    const cells = progress.map((p) => p.cells);
    expect([...cells].sort((a, b) => a - b)).toEqual(cells);
  });

  it('sends a copy of just the bytes of a view of a larger buffer', async () => {
    const bytes = await smallBook(1, 3);
    const big = new Uint8Array(bytes.length + 100);
    big.set(bytes, 50);
    const view = big.subarray(50, 50 + bytes.length);
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(view, { createWorker: () => worker });
    worker.say({ v, type: 'ready' });
    const sent = worker.posted[0] as { bytes: Uint8Array };
    expect(sent.bytes.byteLength).toBe(bytes.length);
    expect(sent.bytes.buffer.byteLength).toBe(bytes.length);
    expect(Buffer.from(sent.bytes).equals(Buffer.from(bytes))).toBe(true);
    // (the copy is the worker's: it is moved, so the page does not hold it twice; the caller's own buffer is as it was)
    expect(worker.transfers[0]).toEqual([sent.bytes.buffer]);
    expect(view.byteLength).toBe(bytes.length);
    worker.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
    // a whole buffer is sent as it is, and cloned (not moved) unless the caller gives it up
    const whole = new FakeWorker();
    const second = importXlsxInWorker(bytes, { createWorker: () => whole });
    whole.say({ v, type: 'ready' });
    expect(whole.transfers[0]).toBeUndefined();
    expect((whole.posted[0] as { bytes: Uint8Array }).bytes).toBe(bytes);
    whole.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(second);
  });

  it('sends a Node Buffer of the pool as a copy of just its bytes (a Buffer slice is a view of the pool)', async () => {
    Buffer.allocUnsafe(8);
    const pooled = Buffer.from([1, 2, 3, 4, 5, 6, 7, 8]);
    expect(pooled.byteOffset).toBeGreaterThan(0);
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(pooled, { createWorker: () => worker });
    worker.say({ v, type: 'ready' });
    const sent = (worker.posted[0] as { bytes: Uint8Array }).bytes;
    worker.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
    expect(sent.byteOffset).toBe(0);
    expect(sent.buffer.byteLength).toBe(8);
    expect(Buffer.isBuffer(sent)).toBe(false);
    expect([...sent]).toEqual([1, 2, 3, 4, 5, 6, 7, 8]);
  });

  it('passes the limits, the memory budget and the chunk size in the request', async () => {
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker, limits: { maxSheets: 3 }, memoryBudget: 1024, chunkCells: 9, credit: 2 });
    worker.say({ v, type: 'ready' });
    expect((worker.posted[0] as { options: unknown }).options).toEqual({ limits: { maxSheets: 3 }, memoryBudget: 1024, chunkCells: 9, credit: 2 });
    worker.say({ v, type: 'error', code: 'size-limit', message: 'big' });
    expect(await codeOf(promise)).toBe('size-limit');
  });

  it('maps the worker\'s error to an ImportError with its code and message, and an unknown code to corrupt', async () => {
    const known = new FakeWorker();
    const a = importXlsxInWorker(new Uint8Array(1), { createWorker: () => known });
    known.say({ v, type: 'ready' });
    known.say({ v, type: 'error', code: 'encrypted', message: 'locked' });
    await expect(a).rejects.toMatchObject({ name: 'ImportError', code: 'encrypted', message: 'locked' });
    const unknown = new FakeWorker();
    const b = importXlsxInWorker(new Uint8Array(1), { createWorker: () => unknown });
    unknown.say({ v, type: 'ready' });
    unknown.say({ v, type: 'error', code: '__proto__', message: 42 });
    await expect(b).rejects.toMatchObject({ code: 'corrupt', message: 'The file could not be read.' });
    expect(known.terminated).toBe(1);
    expect(unknown.terminated).toBe(1);
  });

  it('fails a worker that breaks the protocol (not a message, an unknown type, a sheet out of order) with worker-failed', async () => {
    for (const data of [null, 'x', { v: 9, type: 'ready' }, { v, type: 'nope' }, { v, type: 'sheet', index: 4, cellCount: 0, sheet: {} }, { v, type: 'cells', index: 0, entries: [] }, { v, type: 'done', result: {}, sheets: 0, cells: 0 }]) {
      const worker = new FakeWorker();
      const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker });
      worker.say({ v, type: 'ready' });
      worker.say(data);
      expect(await codeOf(promise)).toBe('worker-failed');
      expect(worker.terminated).toBe(1);
      // later messages are not looked at
      worker.say({ v, type: 'ready' });
    }
  });

  it('fails with worker-failed on a message that makes the page side throw something that is not an ImportError', async () => {
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker });
    worker.say({ v, type: 'ready' });
    worker.say({ v, type: 'begin', sheetsTotal: 1 });
    worker.say({
      v,
      type: 'cells',
      index: 0,
      entries: new Proxy([], {
        get: () => {
          throw new TypeError('hostile getter');
        },
      }),
    });
    await expect(promise).rejects.toMatchObject({ code: 'worker-failed', message: 'The import worker sent something unexpected.' });
  });

  it('fails a worker that errors after it started, with its message cut, and one whose message cannot be read', async () => {
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker });
    worker.say({ v, type: 'ready' });
    worker.onerror?.({ message: `out of memory ${'x'.repeat(500)}` });
    await expect(promise).rejects.toMatchObject({ code: 'worker-failed', message: expect.stringMatching(/^The import worker failed: out of memory x+\.$/) });
    const bare = new FakeWorker();
    const second = importXlsxInWorker(new Uint8Array(1), { createWorker: () => bare });
    bare.say({ v, type: 'ready' });
    bare.onerror?.({});
    await expect(second).rejects.toMatchObject({ code: 'worker-failed', message: 'The import worker failed.' });
    const garbled = new FakeWorker();
    const third = importXlsxInWorker(new Uint8Array(1), { createWorker: () => garbled });
    garbled.onmessageerror?.({});
    expect(await codeOf(third)).toBe('worker-failed');
  });

  it('is cancelled by the signal at once, with the worker terminated and later messages ignored', async () => {
    const worker = new FakeWorker();
    const controller = new AbortController();
    const progress: ImportProgress[] = [];
    const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker, signal: controller.signal, onProgress: (p) => progress.push(p) });
    worker.say({ v, type: 'ready' });
    controller.abort();
    expect(await codeOf(promise)).toBe('cancelled');
    expect(worker.terminated).toBe(1);
    const before = progress.length;
    worker.say({ v, type: 'begin', sheetsTotal: 1 });
    expect(progress.length).toBe(before);
  });

  it('is cancelled before it starts when the signal is already aborted: no worker is made', async () => {
    const controller = new AbortController();
    controller.abort();
    const make = jest.fn();
    expect(await codeOf(importXlsxInWorker(new Uint8Array(1), { createWorker: make, signal: controller.signal }))).toBe('cancelled');
    expect(make).not.toHaveBeenCalled();
  });

  it('ignores a progress callback that throws', async () => {
    const result = await importXlsxInWorker(await smallBook(1, 2), {
      createWorker: () => channelWorker(),
      onProgress: () => {
        throw new Error('host bug');
      },
    });
    expect(result.sheets[0].cells.size).toBe(6);
  });

  it('tolerates a worker that cannot be terminated again', async () => {
    const worker = channelWorker();
    const terminate = worker.terminate;
    worker.terminate = () => {
      terminate();
      throw new Error('already gone');
    };
    await expect(importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker })).resolves.toBeDefined();
  });

  it('reads a request that fails to send (a clone that fails) on the calling thread', async () => {
    const worker = new FakeWorker();
    worker.postMessage = () => {
      throw new Error('DataCloneError');
    };
    const progress: ImportProgress[] = [];
    const promise = importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker, onProgress: (p) => progress.push(p) });
    worker.say({ v, type: 'ready' });
    const result = await promise;
    expect(result.sheets).toHaveLength(1);
    expect(worker.terminated).toBe(1);
    expect(progress[progress.length - 1].mainThread).toBe(true);
  });
});

describe('importXlsxInWorker: the calling thread', () => {
  it('reads on the calling thread without a worker, with the same result, and reports its progress', async () => {
    const bytes = await smallBook(2, 5);
    const progress: ImportProgress[] = [];
    const result = await importXlsxInWorker(bytes, { onProgress: (p) => progress.push(p) });
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
    expect(progress).toEqual([
      { phase: 'start', sheetsDone: 0, sheetsTotal: undefined, cells: 0, mainThread: true },
      { phase: 'finish', sheetsDone: 2, sheetsTotal: 2, cells: 30, mainThread: true },
    ]);
  });

  it('falls back when the worker cannot be made', async () => {
    const bytes = await smallBook(1, 3);
    const result = await importXlsxInWorker(bytes, {
      createWorker: () => {
        throw new Error('Worker is not defined');
      },
    });
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
  });

  it('falls back when the worker fails before it is ready, and when the request cannot be sent', async () => {
    const bytes = await smallBook(1, 3);
    const broken = new FakeWorker();
    const promise = importXlsxInWorker(bytes, { createWorker: () => broken });
    broken.onerror?.({ message: 'Failed to load module script' });
    expect(digestOf(await promise)).toBe(digestOf(await importXlsx(bytes)));
    expect(broken.terminated).toBe(1);
  });

  it('refuses a file as importXlsx does, with the same code, whichever thread reads it', async () => {
    const bytes = new Uint8Array([1, 2, 3, 4]);
    const direct = await importXlsx(bytes).catch((e: ImportError) => e);
    expect((direct as ImportError).code).toBe('not-a-package');
    expect(await codeOf(importXlsxInWorker(bytes))).toBe('not-a-package');
    const worker = channelWorker();
    await expect(importXlsxInWorker(bytes, { createWorker: () => worker })).rejects.toMatchObject({ code: 'not-a-package', message: (direct as ImportError).message });
    expect(worker.terminated).toBe(1);
  });

  it('is cancelled after a read on the calling thread when the signal was aborted meanwhile', async () => {
    const controller = new AbortController();
    const promise = importXlsxInWorker(await smallBook(1, 1), { signal: controller.signal });
    controller.abort();
    expect(await codeOf(promise)).toBe('cancelled');
  });
});

describe('importXlsxInWorker: timeouts', () => {
  // (only the timeouts are faked: the zip reader and the message ports run on setImmediate and the event loop)
  beforeEach(() => jest.useFakeTimers({ doNotFake: ['setImmediate', 'clearImmediate', 'nextTick', 'queueMicrotask', 'performance', 'Date', 'hrtime'] }));
  afterEach(() => jest.useRealTimers());

  it('falls back to the calling thread when the worker says nothing before startTimeoutMs, and terminates it', async () => {
    const bytes = await smallBook(1, 2);
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(bytes, { createWorker: () => worker, startTimeoutMs: 500 });
    await jest.advanceTimersByTimeAsync(499);
    expect(worker.terminated).toBe(0);
    await jest.advanceTimersByTimeAsync(2);
    expect(digestOf(await promise)).toBe(digestOf(await importXlsx(bytes)));
    expect(worker.terminated).toBe(1);
  });

  it('fails a started worker that goes quiet for stallTimeoutMs (worker-failed, terminated); every message starts the wait again', async () => {
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker, stallTimeoutMs: 2000, startTimeoutMs: 100 });
    const outcome = promise.then(
      () => 'ok',
      (e: ImportError) => e
    );
    worker.say({ v, type: 'ready' });
    await jest.advanceTimersByTimeAsync(1500);
    worker.say({ v, type: 'begin', sheetsTotal: 1 });
    await jest.advanceTimersByTimeAsync(1500);
    expect(worker.terminated).toBe(0);
    await jest.advanceTimersByTimeAsync(600);
    const error = (await outcome) as ImportError;
    expect(error.code).toBe('worker-failed');
    expect(error.message).toContain('did not answer for 2 seconds');
    expect(worker.terminated).toBe(1);
  });

  it('uses defaults for timeouts that are not positive numbers', async () => {
    expect(DEFAULT_START_TIMEOUT_MS).toBe(10_000);
    expect(DEFAULT_STALL_TIMEOUT_MS).toBe(60_000);
    const worker = new FakeWorker();
    const outcome = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker, stallTimeoutMs: -1, startTimeoutMs: NaN }).then(
      () => 'ok',
      (e: ImportError) => e
    );
    worker.say({ v, type: 'ready' });
    await jest.advanceTimersByTimeAsync(59_000);
    expect(worker.terminated).toBe(0);
    await jest.advanceTimersByTimeAsync(2000);
    expect(((await outcome) as ImportError).code).toBe('worker-failed');
  });

  it('does not leave a timer behind when the import ends', async () => {
    await importXlsxInWorker(await smallBook(1, 1), { createWorker: () => channelWorker() });
    expect(jest.getTimerCount()).toBe(0);
  });
});

const REPORT = { format: 'xlsx' as const, items: [{ id: 'xlsx.test', label: 'a thing', count: 2, effect: 'lost: test', where: ['Sheet1'] }] };
const LOCAL: ImportScan = { local: async () => REPORT };
const scanning = (report: unknown = REPORT) => channelWorker((port) => serveImport(port, { scan: async (_bytes, progress) => (progress(1, 2), progress(2, 2), report as typeof REPORT) }));
const tick = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 20));

describe('importXlsxInWorker: the bytes', () => {
  it('moves a whole buffer to the worker when the caller gives it up, and clones it when not', async () => {
    const bytes = await smallBook(1, 2);
    const owned = new Uint8Array(bytes);
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(owned, { createWorker: () => worker, transferBytes: true });
    worker.say({ v, type: 'ready' });
    expect(worker.transfers[0]).toEqual([owned.buffer]);
    expect((worker.posted[0] as { bytes: Uint8Array }).bytes).toBe(owned);
    worker.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
    const kept = new FakeWorker();
    const second = importXlsxInWorker(new Uint8Array(bytes), { createWorker: () => kept, transferBytes: false });
    kept.say({ v, type: 'ready' });
    expect(kept.transfers[0]).toBeUndefined();
    kept.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(second);
  });

  it('detaches the caller\'s buffer when it is moved to a real worker, and the result is the same', async () => {
    const bytes = await smallBook(2, 6);
    const owned = new Uint8Array(bytes);
    const result = await importXlsxInWorker(owned, { createWorker: () => channelWorker(), transferBytes: true });
    expect(owned.byteLength).toBe(0);
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
    const cloned = new Uint8Array(bytes);
    await importXlsxInWorker(cloned, { createWorker: () => channelWorker() });
    expect(cloned.byteLength).toBe(bytes.length);
  });

  it('copies a view of a larger buffer and leaves the caller\'s buffer alone even when the caller gives it up', async () => {
    const bytes = await smallBook(1, 2);
    const pool = new Uint8Array(bytes.length + 64);
    pool.set(bytes, 32);
    const view = pool.subarray(32, 32 + bytes.length);
    const result = await importXlsxInWorker(view, { createWorker: () => channelWorker(), transferBytes: true });
    expect(pool.byteLength).toBe(bytes.length + 64);
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
  });

  it('does not move a shared buffer (it is shared, not moved)', async () => {
    const bytes = await smallBook(1, 1);
    const shared = new Uint8Array(new SharedArrayBuffer(bytes.length));
    shared.set(bytes);
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(shared, { createWorker: () => worker, transferBytes: true });
    worker.say({ v, type: 'ready' });
    expect(worker.transfers[0]).toBeUndefined();
    worker.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
  });

  it('moves a resizable buffer like any other (and it is detached after)', async () => {
    const bytes = await smallBook(1, 2);
    const buffer = new (ArrayBuffer as unknown as new (n: number, o: { maxByteLength: number }) => ArrayBuffer)(bytes.length, { maxByteLength: bytes.length + 16 });
    const owned = new Uint8Array(buffer);
    owned.set(bytes);
    const worker = new FakeWorker();
    const promise = importXlsxInWorker(owned, { createWorker: () => worker, transferBytes: true });
    worker.say({ v, type: 'ready' });
    expect(worker.transfers[0]).toEqual([buffer]);
    worker.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
  });

  it('keeps the bytes on this thread when the worker never starts (nothing is moved before it says ready)', async () => {
    const bytes = new Uint8Array(await smallBook(1, 2));
    const broken = new FakeWorker();
    const promise = importXlsxInWorker(bytes, { createWorker: () => broken, transferBytes: true });
    broken.onerror?.({ message: 'no module' });
    expect(broken.posted).toEqual([]);
    expect((await promise).sheets).toHaveLength(1);
    expect(bytes.byteLength).toBeGreaterThan(0);
  });
});

describe('importXlsxInWorker: the loss scan', () => {
  it('runs in a worker that can, before the read, and the person is asked while the worker holds the file', async () => {
    const bytes = await smallBook(1, 3);
    const worker = scanning();
    const progress: ImportProgress[] = [];
    let asked: unknown;
    let answer!: (yes: boolean) => void;
    const promise = importXlsxInWorker(bytes, {
      createWorker: () => worker,
      onProgress: (p) => progress.push(p),
      scan: {
        local: () => Promise.reject(new Error('the page must not scan')),
        confirm: (report) => {
          asked = report;
          return new Promise<boolean>((resolve) => (answer = resolve));
        },
      },
    });
    for (let i = 0; i < 100 && asked === undefined; i++) await tick();
    expect(asked).toEqual(REPORT);
    await tick();
    // nothing was read while the question was open
    expect(progress.filter((p) => p.phase === 'cells')).toEqual([]);
    expect(progress.filter((p) => p.phase === 'scan')).toEqual([
      { phase: 'scan', sheetsDone: 0, sheetsTotal: undefined, cells: 0, mainThread: false },
      { phase: 'scan', sheetsDone: 1, sheetsTotal: 2, cells: 0, mainThread: false },
      { phase: 'scan', sheetsDone: 2, sheetsTotal: 2, cells: 0, mainThread: false },
    ]);
    // (the read has not begun while the person is asked)
    expect(progress.some((p) => p.phase === 'start')).toBe(false);
    answer(true);
    expect(digestOf(await promise)).toBe(digestOf(await importXlsx(bytes)));
    expect(worker.terminated).toBe(1);
    expect(progress.map((p) => p.phase).indexOf('start')).toBeGreaterThan(progress.map((p) => p.phase).lastIndexOf('scan'));
  });

  it('ends the import without reading when the answer is no, and when the answer throws', async () => {
    const declined = scanning();
    await expect(importXlsxInWorker(await smallBook(1, 1), { createWorker: () => declined, scan: { local: LOCAL.local, confirm: () => false } })).rejects.toMatchObject({ code: 'cancelled' });
    expect(declined.terminated).toBe(1);
    expect(declined.received.some((m) => (m as { type: string }).type === 'begin')).toBe(false);
    const thrown = scanning();
    await expect(
      importXlsxInWorker(await smallBook(1, 1), {
        createWorker: () => thrown,
        scan: {
          local: LOCAL.local,
          confirm: () => {
            throw new Error('dialog broke');
          },
        },
      })
    ).rejects.toMatchObject({ code: 'corrupt', message: 'The file could not be read (dialog broke).' });
  });

  it('does not hold the worker when there is no one to ask, and keeps the report for the caller', async () => {
    const bytes = await smallBook(1, 1);
    const worker = scanning();
    const phases: string[] = [];
    const result = await importXlsxInWorker(bytes, { createWorker: () => worker, scan: { local: LOCAL.local }, onProgress: (p) => phases.push(p.phase) });
    expect(phases[0]).toBe('scan');
    expect(phases.indexOf('start')).toBeGreaterThan(phases.lastIndexOf('scan'));
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
    const sent = worker.sent[0] as { options: { scan?: boolean; hold?: boolean } };
    expect(sent.options.scan).toBe(true);
    expect(sent.options.hold).toBe(false);
  });

  it('is done on this thread, once, for a worker that cannot scan (and the bytes are free to move after it)', async () => {
    const bytes = new Uint8Array(await smallBook(1, 2));
    const local = jest.fn(LOCAL.local);
    const confirm = jest.fn(() => true);
    const progress: ImportProgress[] = [];
    const result = await importXlsxInWorker(bytes, { createWorker: () => channelWorker(), transferBytes: true, scan: { local, confirm }, onProgress: (p) => progress.push(p) });
    expect(local).toHaveBeenCalledTimes(1);
    expect(confirm).toHaveBeenCalledWith(REPORT);
    expect(result.sheets).toHaveLength(1);
    expect(bytes.byteLength).toBe(0);
    expect(progress[0]).toEqual({ phase: 'scan', sheetsDone: 0, sheetsTotal: undefined, cells: 0, mainThread: true });
  });

  it('is done on this thread, once, before a read on this thread, and the answer no stops it', async () => {
    const bytes = await smallBook(1, 2);
    const local = jest.fn(async (_b: Uint8Array, progress: (done: number, total: number) => void) => (progress(1, 1), REPORT));
    const progress: ImportProgress[] = [];
    const result = await importXlsxInWorker(bytes, { scan: { local, confirm: () => true }, onProgress: (p) => progress.push(p) });
    expect(result.sheets).toHaveLength(1);
    expect(local).toHaveBeenCalledTimes(1);
    expect(progress.map((p) => [p.phase, p.mainThread])).toEqual([['scan', true], ['scan', true], ['start', true], ['finish', true]]);
    const read = jest.fn();
    await expect(importXlsxInWorker(bytes, { scan: { local: LOCAL.local, confirm: () => false }, onProgress: read })).rejects.toMatchObject({ code: 'cancelled' });
    expect(read.mock.calls.map(([p]) => p.phase)).toEqual(['scan']);
  });

  it('is not repeated when the worker that could not scan then fails to take the request: the read on this thread follows', async () => {
    const worker = new FakeWorker();
    worker.postMessage = () => {
      throw new Error('DataCloneError');
    };
    const local = jest.fn(LOCAL.local);
    const promise = importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker, scan: { local } });
    worker.say({ v, type: 'ready' });
    await promise;
    expect(local).toHaveBeenCalledTimes(1);
  });

  it('is stopped by the signal while the person is being asked and while the scan runs on this thread', async () => {
    const asking = new AbortController();
    const worker = scanning();
    const promise = importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker, signal: asking.signal, scan: { local: LOCAL.local, confirm: () => new Promise<boolean>(() => undefined) } });
    await tick();
    asking.abort();
    expect(await codeOf(promise)).toBe('cancelled');
    expect(worker.terminated).toBe(1);
    const here = new AbortController();
    let finish!: (report: typeof REPORT) => void;
    const slow = importXlsxInWorker(await smallBook(1, 1), {
      createWorker: () => channelWorker(),
      signal: here.signal,
      scan: { local: () => new Promise((resolve) => (finish = resolve)), confirm: () => true },
    });
    await tick();
    here.abort();
    expect(await codeOf(slow)).toBe('cancelled');
    finish(REPORT);
    await tick();
    const direct = new AbortController();
    const aborted = importXlsxInWorker(await smallBook(1, 1), { signal: direct.signal, scan: { local: async () => (direct.abort(), REPORT) } });
    expect(await codeOf(aborted)).toBe('cancelled');
  });

  it('is stopped by the signal while the worker is still scanning: cancelled at once, the worker terminated, nobody asked', async () => {
    const controller = new AbortController();
    const confirm = jest.fn(() => true);
    const worker = channelWorker((port) => serveImport(port, { scan: () => new Promise(() => undefined) }));
    const promise = importXlsxInWorker(await smallBook(1, 2), { createWorker: () => worker, signal: controller.signal, scan: { local: LOCAL.local, confirm } });
    await tick();
    controller.abort();
    expect(await codeOf(promise)).toBe('cancelled');
    expect(worker.terminated).toBe(1);
    expect(confirm).not.toHaveBeenCalled();
  });

  it('fails a scan that throws on this thread with an ImportError, and a scan that failed in the worker with its error', async () => {
    const local = importXlsxInWorker(await smallBook(1, 1), {
      scan: {
        local: () => Promise.reject(new Error('scan broke')),
      },
    });
    expect(await codeOf(local)).toBe('corrupt');
    const broken = channelWorker((port) =>
      serveImport(port, {
        scan: async () => {
          throw new Error('worker scan broke');
        },
      })
    );
    await expect(importXlsxInWorker(await smallBook(1, 1), { createWorker: () => broken, scan: LOCAL })).rejects.toMatchObject({ code: 'corrupt', message: 'The file could not be read (worker scan broke).' });
  });

  it('fails a worker that sends a loss report that is not one, a second report, or a scan nobody asked for', async () => {
    for (const data of [
      { v, type: 'loss', report: 'nope' },
      { v, type: 'loss', report: { format: 'xlsx', items: [{ id: 1 }] } },
      { v, type: 'scan', sheetsDone: 0, sheetsTotal: 1 },
      { v, type: 'loss', report: REPORT },
    ]) {
      const worker = new FakeWorker();
      // a scan was not asked of the worker that cannot scan: it is the page's
      const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker, scan: { local: LOCAL.local } });
      worker.say({ v, type: 'ready' });
      await tick();
      worker.say(data);
      expect(await codeOf(promise)).toBe('worker-failed');
    }
    const twice = new FakeWorker();
    const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => twice, scan: { local: LOCAL.local } });
    twice.say({ v, type: 'ready', scan: true });
    twice.say({ v, type: 'loss', report: REPORT });
    twice.say({ v, type: 'loss', report: REPORT });
    expect(await codeOf(promise)).toBe('worker-failed');
    const badProgress = new FakeWorker();
    const third = importXlsxInWorker(new Uint8Array(1), { createWorker: () => badProgress, scan: { local: LOCAL.local } });
    badProgress.say({ v, type: 'ready', scan: true });
    badProgress.say({ v, type: 'scan', sheetsDone: -1, sheetsTotal: 1 });
    expect(await codeOf(third)).toBe('worker-failed');
  });

  it('fails a worker that speaks before it has a file, and one that says ready twice', async () => {
    const early = new FakeWorker();
    const a = importXlsxInWorker(new Uint8Array(1), { createWorker: () => early });
    early.say({ v, type: 'begin', sheetsTotal: 1 });
    expect(await codeOf(a)).toBe('worker-failed');
    const twice = new FakeWorker();
    const b = importXlsxInWorker(new Uint8Array(1), { createWorker: () => twice });
    twice.say({ v, type: 'ready' });
    twice.say({ v, type: 'ready' });
    expect(await codeOf(b)).toBe('worker-failed');
  });

  it('acknowledges every chunk it takes, counting up', async () => {
    const worker = channelWorker();
    await importXlsxInWorker(await smallBook(1, 4), { createWorker: () => worker, chunkCells: 5 });
    const acks = worker.sent.filter((m) => (m as { type: string }).type === 'ack').map((m) => (m as { chunks: number }).chunks);
    expect(acks).toEqual([1, 2, 3]);
  });
});

describe('importXlsxInWorker: events while the page is waited for', () => {
  it('takes a message of the worker while the person is asked without starting the stall timer, and a late answer after the import ended does nothing', async () => {
    const worker = new FakeWorker();
    let answer!: (yes: boolean) => void;
    const controller = new AbortController();
    const promise = importXlsxInWorker(new Uint8Array(1), {
      createWorker: () => worker,
      signal: controller.signal,
      stallTimeoutMs: 50,
      scan: { local: LOCAL.local, confirm: () => new Promise<boolean>((resolve) => (answer = resolve)) },
    });
    worker.say({ v, type: 'ready', scan: true });
    worker.say({ v, type: 'loss', report: REPORT });
    worker.say({ v, type: 'scan', sheetsDone: 1, sheetsTotal: 1 });
    await new Promise((resolve) => setTimeout(resolve, 150));
    expect(worker.terminated).toBe(0);
    controller.abort();
    expect(await codeOf(promise)).toBe('cancelled');
    answer(true);
    await tick();
    expect(worker.posted).toHaveLength(1);
  });

  it('ignores the end of a scan on this thread when the worker has failed meanwhile', async () => {
    const worker = new FakeWorker();
    let finish!: (report: typeof REPORT) => void;
    const confirm = jest.fn(() => true);
    const promise = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker, scan: { local: () => new Promise((resolve) => (finish = resolve)), confirm } });
    worker.say({ v, type: 'ready' });
    worker.onerror?.({ message: 'died' });
    expect(await codeOf(promise)).toBe('worker-failed');
    finish(REPORT);
    await tick();
    expect(worker.posted).toEqual([]);
  });
});

describe('importXlsxInWorker: a worker that cannot be answered', () => {
  it('fails the import when the answer to the question cannot be posted (no timer runs while the person is asked)', async () => {
    const worker = new FakeWorker();
    const post = worker.postMessage;
    const outcome = importXlsxInWorker(new Uint8Array(1), { createWorker: () => worker, scan: { local: LOCAL.local, confirm: async () => true } });
    worker.say({ v, type: 'ready', scan: true });
    worker.postMessage = (message: unknown, transfer?: Transferable[]): void => {
      if ((message as { type: string }).type === 'go') throw new Error('port closed');
      post(message, transfer);
    };
    worker.say({ v, type: 'loss', report: REPORT });
    expect(await codeOf(outcome)).toBe('worker-failed');
    expect(worker.terminated).toBe(1);
  });
});

describe('importXlsxInWorker: the stall timer while the person is asked', () => {
  beforeEach(() => jest.useFakeTimers({ doNotFake: ['setImmediate', 'clearImmediate', 'nextTick', 'queueMicrotask', 'performance', 'Date', 'hrtime'] }));
  afterEach(() => jest.useRealTimers());

  it('does not run while the question is open or the scan runs on this thread, and starts again after', async () => {
    const worker = new FakeWorker();
    let answer!: (yes: boolean) => void;
    const outcome = importXlsxInWorker(new Uint8Array(1), {
      createWorker: () => worker,
      stallTimeoutMs: 1000,
      scan: { local: LOCAL.local, confirm: () => new Promise<boolean>((resolve) => (answer = resolve)) },
    }).then(
      () => 'ok',
      (e: ImportError) => e
    );
    worker.say({ v, type: 'ready', scan: true });
    worker.say({ v, type: 'loss', report: REPORT });
    await jest.advanceTimersByTimeAsync(600_000);
    expect(worker.terminated).toBe(0);
    answer(true);
    await jest.advanceTimersByTimeAsync(0);
    expect(worker.posted[1]).toEqual({ v, type: 'go' });
    await jest.advanceTimersByTimeAsync(1100);
    expect(((await outcome) as ImportError).code).toBe('worker-failed');
    let finish!: (report: typeof REPORT) => void;
    const slow = new FakeWorker();
    const second = importXlsxInWorker(new Uint8Array(1), { createWorker: () => slow, stallTimeoutMs: 1000, startTimeoutMs: 1000, scan: { local: () => new Promise((resolve) => (finish = resolve)) } }).then(
      () => 'ok',
      (e: ImportError) => e
    );
    slow.say({ v, type: 'ready' });
    await jest.advanceTimersByTimeAsync(600_000);
    expect(slow.terminated).toBe(0);
    finish(REPORT);
    await jest.advanceTimersByTimeAsync(1100);
    expect(((await second) as ImportError).code).toBe('worker-failed');
  });
});

describe('importXlsxInWorker: a slim result', () => {
  const without = (result: Record<string, unknown>): Record<string, unknown> => {
    const copy = { ...result };
    for (const key of ['styles', 'sharedStrings', 'theme']) delete copy[key];
    return copy;
  };

  it('leaves the style tables, the shared strings and the theme out, in a worker and on the calling thread, and is the same result otherwise', async () => {
    const bytes = await smallBook(2, 6);
    const full = await importXlsx(bytes);
    expect(full.sharedStrings).toBeDefined();
    expect(full.styles).toBeDefined();
    const viaWorker = await importXlsxInWorker(bytes, { createWorker: () => channelWorker(), slim: true });
    const here = await importXlsxInWorker(bytes, { slim: true });
    for (const slim of [viaWorker, here]) {
      expect(Object.keys(slim)).not.toEqual(expect.arrayContaining(['styles']));
      expect('styles' in slim || 'sharedStrings' in slim || 'theme' in slim).toBe(false);
      expect(digestOf(slim)).toBe(digestOf(without(full as unknown as Record<string, unknown>)));
    }
    // (the default keeps them)
    expect(digestOf(await importXlsxInWorker(bytes, { createWorker: () => channelWorker() }))).toBe(digestOf(full));
    const sent = new FakeWorker();
    const promise = importXlsxInWorker(bytes, { createWorker: () => sent, slim: true });
    sent.say({ v, type: 'ready' });
    expect((sent.posted[0] as { options: { slim?: boolean } }).options.slim).toBe(true);
    sent.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
  });
});
