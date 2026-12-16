import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';
import { combine, type Reading } from './hostile/readings';

// A key that a room peer chooses must not make one growth step of the cell store big (L10c). Each case runs in a child process (`hostile/blocked-map-probe.ts`) with a heap limit and a time limit: `count` keys of
// one family are set into a `BlockedMap` five times from empty, and the child reports the longest single `set` with each set read at its fastest of the five runs (`growthStepMs`: the step a table's growth costs, the
// collector's pauses, which land in a different set each run, left out), the longest single `set` of a run with the pauses in (`longestSetMs`, the median of the runs) and the heap in use at the end. The test runs the child five times and puts the readings together (below).
//
// The bounds (ten runs of each, on the box the figures come from): a plain `Map` of a million keys has a step of 17 to 22 ms, and the blocked store 1.4 to 2.4 ms for every family below, the normal cell keys and the
// hostile ones alike. `growthStepMs` is asserted below 10 ms: about half of a plain `Map`'s step (the spill removed gives 17 to 19 ms and fails it) and four to five times the store's worst, which leaves room for a loaded runner (the fastest of five readings of each set does not carry the collector's pauses or a scheduler's); under 125% CPU oversubscription one run in nine read 6.4 ms, so the margin is about one and a half times at that load, not more. The `wide` family is a sheet 16,384 columns wide (the model's width, seeded ids): tables of it spill, and the test asserts that some did. `longestSetMs` carries the collector (a scavenge of a million fresh keys: 4 to 14 ms in nine runs of ten, 31 ms in one), so it is not a measure of a
// step and is asserted below 100 ms only, which catches a table that is rebuilt in one go at a size no import allows. The time limit of the child (150 s, measured 1 to 5 s) and the heap limit (1,200 MB, 70 to 330 MB
// held) catch a scan or a per-key object that has crept in.

// Each case runs the child CHILDREN times, one after the other, and asserts the median of the steps and the minimum of the longest sets (`hostile/readings.ts`): one reading of one child carries the runner's stalls and
// the collector's pauses (CI read 102 and 128 ms for `longestSetMs` on Node 22, the pause of a Mark-Compact that a plain `Map` has as well), the median and the minimum of independent children do not. Five, not three: on Node 22 the
// minimum of three children of the `wide` family reached 87% of its bound on a healthy box. The bounds are the ones below, as they were for one reading.
// Which case guards what (each mutation was run against the five cases on Node 22; "fails" means the case fails, "-" means it passes by construction):
//
//   case   keys        stall in every child (60, 70, 150 ms)   spill removed            one stalled child
//   cells  1,000,000   fails (step)                            - (exempt: no table of the cell keys passes BLOCKED_MAP_TABLE_MAX, nothing spills)   passes
//   agree  1,000,000   fails (step)                            fails (step 20 ms)       passes
//   tail   1,000,000   fails (step)                            fails (step 20 ms)       passes
//   wide   1,015,808   fails (step)                            fails (spilledTables 0)  passes
//   long   100,000     fails (step; the stall is at the middle of the keys, index 50,000)   - (exempt: the characters the table is picked from vary, no table spills)   passes
//
// `edge64` and `edge65` (added with the tables of places, 100,000 keys each, one table that spills at BLOCKED_MAP_TABLE_MAX) are the two sides of the length at which a table stops hashing a key by a loop: they were run against the same
// bound and not against each stall above.
// The exemptions: `cells` and `long` guard the growth step of a store that does not spill (a stall, a rebuild in one go) and the heap, not the spill; and `long` has 100,000 keys, so a stall at an index of 100,000 or more (500,000, say) is
// never reached by it, the other four cases guard that size. A stall in ONE child passes every case on purpose: that is the runner's stall or the collector's pause this combination exists to drop (it was run with one stalled child
// in each of the five families, all five cases pass).
// What each reading can detect: `growthStepMs` is the fastest reading of each set inside a child, so a stall at the same index in every run of a child stays in it, and the median needs it in three of five children: this is the
// guard for a table rebuilt in one go (60 ms and up) and for the spill. `longestSetMs` (the minimum) carries the collector, a pause of up to about 90 ms sits in the same range, so it only catches a stall above about 70 to 85 ms
// in all five children; it backs the step up and is not the guard of a 60 ms rebuild. A regression that is in one or two children, or in a rare path only, is not caught: that is the trade for not failing on the runner.
const CHILDREN = 5;
const PROBE = resolve(__dirname, 'hostile/blocked-map-probe.ts');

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
    ['wide', 'cells of a sheet 16,384 columns wide (ids of twelve characters, seeded), where tables spill', 62 * 16_384],
    ['long', 'keys of four hundred characters that differ in one place', 100_000],
    ['edge64', 'keys of 64 characters (the longest a table hashes) that differ in one place, in one table that spills', 100_000],
    ['edge65', 'keys of 65 characters (the shortest a table keeps in a Map) that differ in one place, in one table that spills', 100_000],
  ])('%s: %s (%i keys): no single set is a big step', (family, _what, count) => {
    const reading = combine(Array.from({ length: CHILDREN }, () => probe(family, count)));
    expect(reading.growthStepMs).toBeLessThan(10);
    expect(reading.longestSetMs).toBeLessThan(100);
    expect(reading.heapMb).toBeLessThan(700);
    if (family === 'wide' || family.startsWith('edge')) expect(reading.spilledTables).toBeGreaterThan(0);
  }, CHILDREN * 160_000);
});
