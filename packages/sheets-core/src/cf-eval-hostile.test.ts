import { resolve } from 'node:path';
import { GROWN_FORMULAS } from './export/hostile/cf-grown-formulas';
import { describeHeavy, runChild } from '../../io/src/xlsx/read/hostile/child';

// The conditional format painter over hostile shapes, in child processes with a limited heap and a time limit (`cf-eval-probe.ts`): thousands of rules, 49,152 overlapping ranges over the whole sheet, expensive and deep
// formulas, volatile functions, a hundred other sheets and a chain of names, and three hundred edits. The test asserts only that each child finished and what it reported (counts): memory and time are the child's to survive.

const PROBE = resolve(__dirname, 'export/hostile/cf-eval-probe.ts');
const run = (scenario: string): ReturnType<typeof runChild<Record<string, unknown>>> => runChild<Record<string, unknown>>(PROBE, [scenario], { heapMb: 768, timeoutMs: 240_000 });
const survived = (r: { status: number | null; signal: string | null }): { status: number | null; signal: string | null } => ({ status: r.status, signal: r.signal });

describeHeavy('the conditional format painter on hostile shapes, in child processes', () => {
  it.each(['many-rules', 'huge-ranges', 'expensive', 'deep', 'volatile', 'cross-sheet', 'edits', 'costly-formulas', 'sparse-and-arrays'])('%s: the child finishes and reports what the painter counted', (scenario) => {
    const r = run(scenario);
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ scenario });
    expect(r.out.error).toBeUndefined();
    expect(typeof r.out.painted).toBe('number');
    // (a host that paints again when a frame ran out gets every cell in the end: the frames go on where the one before stopped)
    expect(r.out.settled as number).toBeGreaterThanOrEqual(0);
  });

  it('20 rules over 200,000 cells: the walk is shared and goes over many frames, an edit outside the ranges reads no cell again, one inside walks again, and nothing was cut for good', () => {
    const r = run('stats-200k');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ rules: 20, overScan: 0, tooExpensive: 0, errors: 0 });
    // (one walk of 200,000 cells does not fit a frame; the same walk was not made twenty times; an edit outside the ranges needs no frame beyond the first)
    expect(r.out.frames as number).toBeGreaterThan(1);
    expect(r.out.frames as number).toBeLessThan(400);
    // (the only reads are of the fifty cells asked about, one frame: no walk of the 200,000)
    expect(r.out.outside).toBe(50);
    expect(r.out.outsideFrames).toBe(1);
    expect(r.out.again as number).toBeGreaterThan(1);
  });

  it('formulas that read whole columns or 100,000 cells are not run (counted, nothing thrown), and the rule beside them is applied', () => {
    const r = run('costly-formulas');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ rules: 5, tooExpensive: 4, errors: 0 });
    expect(r.out.painted as number).toBeGreaterThan(0);
  });

  it('a sparse sheet with a cell at row 1,000,000 and formulas that make arrays of a million elements are not run (counted, nothing thrown), and the rule beside them is applied', () => {
    const r = run('sparse-and-arrays');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ rules: 6, tooExpensive: 5, errors: 0, settled: 0 });
    expect(r.out.painted as number).toBeGreaterThan(0);
  });

  // (the first run of each is printed by the child: `firstRunMs`, `rssGrowthMb`)
  it.each(Object.keys(GROWN_FORMULAS))('%s: a rule that reads a text of 32,767 characters and asks for a result far over the run is blocked at its first run, nothing like it is allocated and the child does not abort', (name) => {
    const r = runChild<Record<string, unknown>>(PROBE, ['grown-text', name], { heapMb: 768, timeoutMs: 240_000 });
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out.error).toBeUndefined();
    expect(r.out).toMatchObject({ tooExpensive: 1, errors: 1 });
    expect(r.out.rssGrowthMb as number).toBeLessThan(100);
    expect(r.out.firstRunMs as number).toBeLessThan(1000);
    process.stderr.write(`grown-text ${name}: first run ${String(r.out.firstRunMs)} ms, rss +${String(r.out.rssGrowthMb)} MB\n`);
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
