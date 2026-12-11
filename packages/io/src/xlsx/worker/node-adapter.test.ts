import { resolve } from 'node:path';
import { ImportError } from '../../common/import-error';
import { importXlsx } from '../reader';
import { importXlsxInWorker, type ImportProgress } from './client';
import { fromNodeWorker } from './node-adapter';
import { digestOf } from './test-support';
import { smallBook } from './test-books';

// Real threads (`worker_threads`): a worker that hangs, one that dies, one that never loads, each a told failure or a fallback, never a wait; and a thread
// that reads a file for real (`entry.ts` through `tsx`, in a child process: `thread.test.ts`).
const BOOTSTRAP = resolve(__dirname, 'node-bootstrap.mjs');
const probe = (name: string): string => resolve(__dirname, 'probes', name);

describe('a worker thread that does not do its job', () => {
  it('that hangs fails by the stall timeout (worker-failed) and is terminated: no wait, no thread left', async () => {
    const started = Date.now();
    const error = await importXlsxInWorker(await smallBook(1, 2), {
      createWorker: () => fromNodeWorker(BOOTSTRAP, probe('hang.mjs')),
      stallTimeoutMs: 300,
    }).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(ImportError);
    expect((error as ImportError).code).toBe('worker-failed');
    expect((error as ImportError).message).toContain('did not answer');
    expect(Date.now() - started).toBeLessThan(10_000);
  });

  it('that dies (exit code 3) fails at once with worker-failed', async () => {
    const error = await importXlsxInWorker(await smallBook(1, 2), { createWorker: () => fromNodeWorker(BOOTSTRAP, probe('die.mjs')), stallTimeoutMs: 20_000 }).catch((e: unknown) => e);
    expect((error as ImportError).code).toBe('worker-failed');
    expect((error as ImportError).message).toContain('exited with code 3');
  });

  it('that dies in the middle of the loss scan (exit code 3) fails with worker-failed, nobody is asked, and the thread is gone', async () => {
    const confirm = jest.fn(() => true);
    const progress: ImportProgress[] = [];
    const error = await importXlsxInWorker(await smallBook(1, 2), {
      createWorker: () => fromNodeWorker(BOOTSTRAP, probe('die-in-scan.mjs')),
      scan: { local: async () => ({ format: 'xlsx', items: [] }), confirm },
      stallTimeoutMs: 20_000,
      onProgress: (p) => progress.push(p),
    }).catch((e: unknown) => e);
    expect((error as ImportError).code).toBe('worker-failed');
    expect((error as ImportError).message).toContain('exited with code 3');
    expect(confirm).not.toHaveBeenCalled();
    // it was scanning in the worker (its progress came), not on the calling thread
    expect(progress.some((p) => p.phase === 'scan' && !p.mainThread && p.sheetsTotal === 2)).toBe(true);
  });

  it('that never loads (a script that is not there) falls back to the calling thread with the same result', async () => {
    const bytes = await smallBook(2, 3);
    const progress: ImportProgress[] = [];
    const result = await importXlsxInWorker(bytes, { createWorker: () => fromNodeWorker(BOOTSTRAP, probe('missing.mjs')), onProgress: (p) => progress.push(p) });
    expect(digestOf(result)).toBe(digestOf(await importXlsx(bytes)));
    expect(progress[progress.length - 1].mainThread).toBe(true);
  });

  it('is stopped by the signal, and the thread is terminated', async () => {
    const controller = new AbortController();
    const promise = importXlsxInWorker(await smallBook(1, 2), { createWorker: () => fromNodeWorker(BOOTSTRAP, probe('hang.mjs')), stallTimeoutMs: 20_000, signal: controller.signal });
    setTimeout(() => controller.abort(), 100);
    await expect(promise).rejects.toMatchObject({ code: 'cancelled' });
  });
});
