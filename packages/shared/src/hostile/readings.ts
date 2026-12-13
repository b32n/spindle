// How the readings of the children of `blocked-map-hostile.test.ts` are put together (kept apart so that jest runs it as code, with its own test: `hostile/readings.test.ts`).
export interface Reading {
  growthStepMs: number;
  longestSetMs: number;
  heapMb: number;
  spilledTables: number;
}

export function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)];
}

// The children are independent processes. `growthStepMs` is the median of them: a stall of the runner that lands in one child does not move it. `longestSetMs` carries the collector's pauses (a Mark-Compact of a
// million fresh keys is 80 to 120 ms, with a plain `Map` as well), which land in a different child each time, so it is the minimum of the children: a table rebuilt in one go at a size no import allows is in every
// child and stays in the minimum, a pause is not. The heap is the worst child's, and the spilled tables the fewest of any child.
export function combine(readings: Reading[]): Reading {
  return {
    growthStepMs: median(readings.map((r) => r.growthStepMs)),
    longestSetMs: Math.min(...readings.map((r) => r.longestSetMs)),
    heapMb: Math.max(...readings.map((r) => r.heapMb)),
    spilledTables: Math.min(...readings.map((r) => r.spilledTables)),
  };
}
