import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { runChild } from '../read/hostile/child';
import { smallBook } from './test-books';

// A real worker thread reading real files (`entry.ts` as the worker script, through `tsx`): the result is the calling thread's, whatever the chunk size.
// In a child process, as the heavy tests are (a thread with its own heap beside the one of the test run).
const PROBE = resolve(__dirname, 'probes', 'thread-probe.ts');
const CORPUS = resolve(__dirname, '../../../../../fixtures/xlsx');
interface Out {
  same: boolean;
  ms: number;
  stallMs: number;
  cells: number;
}

describe('a real worker thread', () => {
  it.each(['cell-types.xlsx', 'cf-rules.xlsx', 'grid-objects.xlsx'])('reads %s as the calling thread does (chunks of 7 cells and the default)', (name) => {
    for (const chunk of ['7', undefined]) {
      const { out, status, signal, stderr } = runChild<Out>(PROBE, chunk === undefined ? [join(CORPUS, name)] : [join(CORPUS, name), chunk], { heapMb: 1024, timeoutMs: 120_000 });
      expect({ status, signal, stderr: status === 0 ? '' : stderr }).toEqual({ status: 0, signal: null, stderr: '' });
      expect(out.same).toBe(true);
      expect(out.cells).toBeGreaterThan(0);
    }
  });

  it('reads a sheet of 30,000 rows (90,000 cells) in chunks, with the result of the calling thread', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'spindle-thread-'));
    try {
      const file = join(dir, 'rows.xlsx');
      writeFileSync(file, await smallBook(1, 30_000));
      const { out, status, signal, stderr } = runChild<Out>(PROBE, [file], { heapMb: 2048, timeoutMs: 300_000 });
      expect({ status, signal, stderr: status === 0 ? '' : stderr }).toEqual({ status: 0, signal: null, stderr: '' });
      expect(out.same).toBe(true);
      expect(out.cells).toBe(90_000);
      // (how long the calling thread was kept from its event loop is reported by the probe, for the benchmark; a timing bound would flake across Node versions and loads)
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
