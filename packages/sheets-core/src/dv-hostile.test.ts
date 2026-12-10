import { resolve } from 'node:path';
import { GROWN_FORMULAS } from './export/hostile/cf-grown-formulas';
import { describeHeavy, runChild } from '../../io/src/xlsx/read/hostile/child';

// The data validation checker over hostile shapes, in child processes with a limited heap and a time limit (`export/hostile/dv-eval-probe.ts`): lists over ninety and two hundred thousand cells, formulas that are
// expensive or grow, a paste of twenty thousand cells under five thousand rules, a paste under a list that is relative to the cell, rules with the most ranges, odd list sources, a chain of names. The test asserts only
// that each child finished and what it reported (counts): memory and time are proved by the child surviving, never read in this process.

const PROBE = resolve(__dirname, 'export/hostile/dv-eval-probe.ts');
const run = (scenario: string, ...more: string[]): ReturnType<typeof runChild<Record<string, unknown>>> => runChild<Record<string, unknown>>(PROBE, [scenario, ...more], { heapMb: 768, timeoutMs: 240_000 });
const survived = (r: { status: number | null; signal: string | null }): { status: number | null; signal: string | null } => ({ status: r.status, signal: r.signal });

describeHeavy('the data validation checker on hostile shapes, in child processes', () => {
  it('a list over 90,000 cells offers the first 1,000, reads up to 32,768 items (and says it read no more), and judges an entry against the ones it read', () => {
    const r = run('big-list');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ options: 1000, total: 32_768, over: true, inRead: true, past: false, tooExpensive: 0, errors: 0 });
  });

  it('a list over 200,000 cells is over what a run may cost: no list is offered, an entry is allowed and it is counted, nothing is thrown', () => {
    const r = run('oversized-list');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ options: null, entry: true, tooExpensive: 1, errors: 0 });
  });

  it('formulas that read whole columns, INDIRECT, an array of two million elements and a text of 30,000 characters: the four that cost too much are not run (counted), the entry is allowed, the cheap one is judged', () => {
    const r = run('expensive');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ allowed: 5, tooExpensive: 4, errors: 0 });
    expect((r.out.notes as string[]).filter((n) => n === 'tooExpensive')).toHaveLength(4);
  });

  it.each(Object.keys(GROWN_FORMULAS))('%s: a rule that reads a text of 32,767 characters and asks for a result far over the run is blocked at its first run (once, then not run again), nothing like it is allocated, and the entry is allowed', (name) => {
    const r = run('grown-text', name);
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out.error).toBeUndefined();
    expect(r.out).toMatchObject({ ok: true, note: 'tooExpensive', tooExpensive: 1, errors: 0 });
    expect(r.out.rssGrowthMb as number).toBeLessThan(150);
    expect(r.out.firstRunMs as number).toBeLessThan(2000);
    process.stderr.write(`dv grown-text ${name}: first run ${String(r.out.firstRunMs)} ms, rss +${String(r.out.rssGrowthMb)} MB\n`);
  });

  it('a paste of 20,000 cells under 5,000 rules: the looks at the rules are bounded, the cells past them are allowed and counted, the ones before are judged', () => {
    const r = run('paste-many-rules');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ errors: 0 });
    expect(r.out.overBudget as number).toBeGreaterThan(10_000);
    expect(r.out.stopped as number).toBeGreaterThan(0);
    expect((r.out.stopped as number) + (r.out.allowed as number)).toBe(20_000);
  });

  it('a paste of 3,000 cells under a list relative to the cell that reads 2,000 cells: the work of the operation is bounded, the rest are allowed and counted', () => {
    const r = run('paste-relative-lists');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ errors: 0, tooExpensive: 0 });
    expect(r.out.overBudget as number).toBeGreaterThan(1000);
  });

  it('48 rules of 1,024 ranges each over the whole sheet are resolved and searched, and an entry is judged by the first', () => {
    const r = run('huge-ranges');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ resolved: 48, ok: [true, false, false], errors: 0 });
  });

  it('a source that is one cell holding a long text, a sheet that is not there and #REF! are no list: the entry is allowed and counted', () => {
    const r = run('odd-sources');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ one: 1, missing: true, ref: true, unevaluable: 2, errors: 0 });
  });

  it('a chain of 50 names that read each other in a book of 100 sheets loops nowhere: the list is offered or is not, and nothing is thrown', () => {
    const r = run('name-chain');
    expect(survived(r)).toEqual({ status: 0, signal: null });
    expect(r.out.error).toBeUndefined();
    expect(r.out).toMatchObject({ errors: 0 });
  });
});
