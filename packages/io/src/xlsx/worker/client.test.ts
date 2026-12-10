import { ImportError } from '../../common/import-error';
import { importXlsx } from '../reader';
import { importXlsxInWorker, DEFAULT_START_TIMEOUT_MS, DEFAULT_STALL_TIMEOUT_MS, type ImportProgress, type ImportWorker } from './client';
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
  postMessage = (message: unknown): void => void this.posted.push(message);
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
    const sent = worker.posted[0] as { bytes: Uint8Array };
    expect(sent.bytes.byteLength).toBe(bytes.length);
    expect(sent.bytes.buffer.byteLength).toBe(bytes.length);
    expect(Buffer.from(sent.bytes).equals(Buffer.from(bytes))).toBe(true);
    worker.say({ v, type: 'error', code: 'corrupt', message: 'x' });
    await codeOf(promise);
    // a whole buffer is sent as it is
    const whole = new FakeWorker();
    const second = importXlsxInWorker(bytes, { createWorker: () => whole });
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
    const promise = importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker, limits: { maxSheets: 3 }, memoryBudget: 1024, chunkCells: 9 });
    expect((worker.posted[0] as { options: unknown }).options).toEqual({ limits: { maxSheets: 3 }, memoryBudget: 1024, chunkCells: 9 });
    worker.say({ v, type: 'error', code: 'size-limit', message: 'big' });
    expect(await codeOf(promise)).toBe('size-limit');
  });

  it('maps the worker\'s error to an ImportError with its code and message, and an unknown code to corrupt', async () => {
    const known = new FakeWorker();
    const a = importXlsxInWorker(new Uint8Array(1), { createWorker: () => known });
    known.say({ v, type: 'error', code: 'encrypted', message: 'locked' });
    await expect(a).rejects.toMatchObject({ name: 'ImportError', code: 'encrypted', message: 'locked' });
    const unknown = new FakeWorker();
    const b = importXlsxInWorker(new Uint8Array(1), { createWorker: () => unknown });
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
    const result = await importXlsxInWorker(await smallBook(1, 1), { createWorker: () => worker, onProgress: (p) => progress.push(p) });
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
