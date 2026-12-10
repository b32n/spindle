import { buildShape, type ShapeName } from './hostile/shapes';
import { describeHeavy, importInChild, SURVIVED, survived, type ChildOptions, type ChildRun } from './hostile/child';

// ---------------------------------------------------------------------------
// The shapes of data validation a hostile file can ask for (S18), imported in a child process with a limited heap (see `hostile-memory.test.ts`): a million rules, a million rules that are not valid, ranges by the hundred
// thousand in one `sqref`, twenty thousand rules with the longest formulas and messages, an extension nested far past the depth cap. Memory and time are facts the child proves by surviving; the tests assert what the
// import gave (counts, warnings, loss items), which does not vary by machine. The same logic is covered in the process by `data-validation.test.ts`.
// ---------------------------------------------------------------------------

async function build(shape: ShapeName, heapMb: number, timeoutMs: number, limits?: ChildOptions['limits']): Promise<ChildRun> {
  return importInChild(await buildShape(shape), { heapMb, timeoutMs, limits });
}

describeHeavy('hostile data validations (S18)', () => {
  it('dv-1m-rules: a million rules keep the 100,000 of maxDvRules, build nothing for the rest, and count them in one loss item with one warning', async () => {
    const run = await build('dv-1m-rules', 384, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ dvRules: 100_000, dvRanges: 100_000 });
    expect(run.probe.firstWarnings.filter((w) => /maxDvRules/.test(w))).toHaveLength(1);
    expect(run.probe.limitLoss).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'data validation rule(s) left out', count: 900_000 }]);
  }, 240_000);

  it('dv-1m-invalid: a million rules the schema does not allow keep none, build no list of them, and say so once', async () => {
    const run = await build('dv-1m-invalid', 384, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ dvRules: 0, dvRanges: 0 });
    expect(run.probe.firstWarnings.filter((w) => /xlsx\.dv\.unsupported/.test(w))).toHaveLength(1);
  }, 240_000);

  it('dv-100k-range-sqref: a hundred thousand ranges in one sqref keep 1,024 and count the rest', async () => {
    const run = await build('dv-100k-range-sqref', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ dvRules: 1, dvRanges: 1024 });
    expect(run.probe.limitLoss).toMatchObject([{ label: 'data validation range(s) left out', count: 100_000 - 1024 }]);
  }, 120_000);

  it('dv-1m-range-sqref: a million ranges in one sqref (9 MB of attribute) the same, in a small heap', async () => {
    const run = await build('dv-1m-range-sqref', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ dvRules: 1, dvRanges: 1024 });
    expect(run.probe.limitLoss).toMatchObject([{ label: 'data validation range(s) left out', count: 1_000_000 - 1024 }]);
  }, 120_000);

  it('dv-long-text: 2,000 rules with formulas of 8,000 characters and messages of 5,000 keep what fits (the messages cut to 32 and 255, the formulas kept: 8,192 is the reader’s bound), in a small heap', async () => {
    const run = await build('dv-long-text', 512, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    const sheet = run.probe.sheets[0];
    expect(sheet.dvRules).toBe(2_000);
    // (the probe adds the formulas, the error message and the prompt: the titles are not counted)
    expect(sheet.dvChars).toBe(2_000 * (8000 + 8000 + 255 + 255));
    expect(run.probe.firstWarnings.filter((w) => /xlsx\.dv\.messageCut/.test(w))).toHaveLength(1);
  }, 240_000);

  it('dv-deep-ext: an extension nested a hundred thousand deep is damage the scanner stops at (the rule read before it is kept), and nothing recurses', async () => {
    const run = await build('dv-deep-ext', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ dvRules: 1 });
    expect(run.probe.firstWarnings.some((w) => /not well-formed/.test(w))).toBe(true);
  }, 120_000);

  it('dv-deep-formula: a formula element nested a hundred thousand deep is damage the scanner stops at too', async () => {
    const run = await build('dv-deep-formula', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ dvRules: 0 });
  }, 120_000);
});
