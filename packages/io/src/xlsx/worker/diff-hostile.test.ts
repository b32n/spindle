import { SHAPES } from '../read/hostile/shapes';
import { describeHeavy, runChild } from '../read/hostile/child';
import { resolve } from 'node:path';

// ---------------------------------------------------------------------------
// The hostile corpus (every shape of `read/hostile/shapes.ts`: bombs, floods of rows, cells, names, parts, relationships, comments, rules) through the worker
// and on the calling thread: the same outcome for each, the whole result as one digest or the same refusal. In child processes with a limited heap, the shapes
// in eight groups, as nothing about their size is asserted in the test run. The worker is bounded by the very limits the calling thread has (it runs the same reader).
// ---------------------------------------------------------------------------

const PROBE = resolve(__dirname, 'probes', 'diff-probe.ts');
const NAMES = Object.keys(SHAPES);
const GROUPS = 8;

interface Out {
  results: Array<{ name: string; same: boolean; outcome: string; ms: number }>;
}

describeHeavy('the hostile corpus through the worker', () => {
  it('has the shapes the reader tests have', () => {
    expect(NAMES.length).toBeGreaterThanOrEqual(60);
  });

  for (let group = 0; group < GROUPS; group++) {
    const names = NAMES.filter((_, i) => i % GROUPS === group);
    it(`group ${group + 1} of ${GROUPS}: ${names.length} shapes give the same outcome`, () => {
      const { out, status, signal, stderr } = runChild<Out>(PROBE, [JSON.stringify(names)], { heapMb: 4096, timeoutMs: 900_000, gc: true });
      expect({ status, signal, stderr: status === 0 ? '' : stderr }).toEqual({ status: 0, signal: null, stderr: '' });
      expect(out.results.map((r) => r.name)).toEqual(names);
      expect(out.results.filter((r) => !r.same)).toEqual([]);
    }, 1_000_000);
  }

  // 130,000 distinct strings of 1,030 characters (a table update far past what a call can take its arguments from): in the default chunks and in one chunk of all the cells
  for (const chunkCells of [undefined, 1_000_000]) {
    it(`many distinct long shared strings, unused and used by one cell each, are read through the worker (chunks of ${chunkCells ?? 'the default size'})`, () => {
      const names = ['sst-130k-long-unused', 'sst-130k-long-cells'];
      const args = [JSON.stringify(names), ...(chunkCells === undefined ? [] : [String(chunkCells)])];
      const { out, status, signal, stderr } = runChild<Out>(PROBE, args, { heapMb: 4096, timeoutMs: 900_000, gc: true });
      expect({ status, signal, stderr: status === 0 ? '' : stderr }).toEqual({ status: 0, signal: null, stderr: '' });
      expect(out.results.map((r) => r.name)).toEqual(names);
      expect(out.results.filter((r) => !r.same)).toEqual([]);
      // (the same outcome would also be true of two refusals: the file is read)
      expect(out.results.map((r) => r.outcome.slice(0, 2))).toEqual(['ok', 'ok']);
    }, 1_000_000);
  }
});
