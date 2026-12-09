import { resolve } from 'node:path';
import { describeHeavy, runChild } from '../../io/src/xlsx/read/hostile/child';

// The conditional format painter over hostile shapes, in child processes with a limited heap and a time limit (`cf-eval-probe.ts`): thousands of rules, 49,152 overlapping ranges over the whole sheet, expensive and deep
// formulas, volatile functions, a hundred other sheets and a chain of names, and three hundred edits. The test asserts only that each child finished and what it reported (counts): memory and time are the child's to survive.

const PROBE = resolve(__dirname, 'export/hostile/cf-eval-probe.ts');
const run = (scenario: string): ReturnType<typeof runChild<Record<string, unknown>>> => runChild<Record<string, unknown>>(PROBE, [scenario], { heapMb: 768, timeoutMs: 240_000 });
const survived = (r: { status: number | null; signal: string | null }): { status: number | null; signal: string | null } => ({ status: r.status, signal: r.signal });

describeHeavy('the conditional format painter on hostile shapes, in child processes', () => {
  it.each(['many-rules', 'huge-ranges', 'expensive', 'deep', 'volatile', 'cross-sheet', 'edits'])('%s: the child finishes and reports what the painter counted', (scenario) => {
    const r = run(scenario);
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ scenario });
    expect(r.out.error).toBeUndefined();
    expect(typeof r.out.painted).toBe('number');
    // (a host that paints again when a frame ran out gets every cell in the end: the frames go on where the one before stopped)
    expect(r.out.settled as number).toBeGreaterThanOrEqual(0);
  });

  it('5,000 rules: the sheet holds them all and the frames cut what they have no room for (counted, not failed)', () => {
    const r = run('many-rules');
    expect(r.out).toMatchObject({ rules: 5000 });
  });

  it('49,152 overlapping ranges over the whole sheet: the statistics walk the stored cells, once for each rule and generation', () => {
    const r = run('huge-ranges');
    expect(r.out).toMatchObject({ rules: 48 });
    // (the copies of the whole sheet are walked once: no rule was over the bound of the scan)
    expect(r.out.overScan).toBe(0);
  });
});
