import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';

// A key that a room peer chooses must not make one growth step of the cell store big (L10c). Each case runs in a child process (`hostile/blocked-map-probe.ts`) with a heap limit and a time limit: `count` keys of
// one family are set into a `BlockedMap` five times from empty, and the child reports the longest single `set` with each set read at its fastest of the five runs (`growthStepMs`: the step a table's growth costs, the
// collector's pauses, which land in a different set each run, left out), the longest single `set` of a run with the pauses in (`longestSetMs`, the median of the runs) and the heap in use at the end.
//
// The bounds (ten runs of each, on the box the figures come from): a plain `Map` of a million keys has a step of 17 to 22 ms, and the blocked store 1.4 to 2.4 ms for every family below, the normal cell keys and the
// hostile ones alike. `growthStepMs` is asserted below 6 ms: under a third of a plain `Map`'s step and about two and a half times the store's worst, which leaves room for a loaded runner (the fastest of five readings of
// each set does not carry the collector's pauses or a scheduler's). `longestSetMs` carries the collector (a scavenge of a million fresh keys: 4 to 14 ms in nine runs of ten, 31 ms in one), so it is not a measure of a
// step and is asserted below 100 ms only, which catches a table that is rebuilt in one go at a size no import allows. The time limit of the child (150 s, measured 1 to 5 s) and the heap limit (1,200 MB, 70 to 330 MB
// held) catch a scan or a per-key object that has crept in.

const PROBE = resolve(__dirname, 'hostile/blocked-map-probe.ts');

interface Reading {
  growthStepMs: number;
  longestSetMs: number;
  heapMb: number;
}

function probe(family: string, count: number): Reading {
  const child = spawnSync(process.execPath, ['--max-old-space-size=1200', '--import', 'tsx', PROBE, family, String(count)], { cwd: resolve(__dirname, '..'), encoding: 'utf8', timeout: 150_000, maxBuffer: 1024 * 1024 });
  expect({ status: child.status, signal: child.signal, stderr: child.stderr }).toEqual({ status: 0, signal: null, stderr: '' });
  return JSON.parse(child.stdout.trim().split('\n').pop() as string) as Reading;
}

describe('the growth of a BlockedMap, in a child process, for the keys of cells and for hostile ones', () => {
  it.each([
    ['cells', 'the keys of cells (ids of twelve characters)', 1_000_000],
    ['agree', 'keys that agree in the four characters the table is picked from', 1_000_000],
    ['tail', 'keys with the same first twelve characters and a different tail', 1_000_000],
    ['long', 'keys of four hundred characters that differ in one place', 100_000],
  ])('%s: %s (%i keys): no single set is a big step', (family, _what, count) => {
    const reading = probe(family, count);
    expect(reading.growthStepMs).toBeLessThan(6);
    expect(reading.longestSetMs).toBeLessThan(100);
    expect(reading.heapMb).toBeLessThan(700);
  }, 170_000);
});
