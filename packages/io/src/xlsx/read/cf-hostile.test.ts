import { buildShape, type ShapeName } from './hostile/shapes';
import { describeHeavy, importInChild, SURVIVED, survived, type ChildOptions, type ChildRun } from './hostile/child';

// ---------------------------------------------------------------------------
// The shapes of conditional formatting a hostile file can ask for (S17), imported in a child process with a limited heap (see `hostile-memory.test.ts`): a million rules, a million blocks, ranges by the hundred
// thousand in one `sqref`, 50 MB of rules kept as written, an extension nested far past the depth cap, a root that declares a thousand prefixes over a hundred thousand rules kept as written. Memory and time are
// facts the child proves by surviving; the tests assert what the import gave (counts, warnings, loss items), which does not vary by machine. The same logic is covered in the process by `conditional-format.test.ts`.
// ---------------------------------------------------------------------------

async function build(shape: ShapeName, heapMb: number, timeoutMs: number, limits?: ChildOptions['limits']): Promise<ChildRun> {
  return importInChild(await buildShape(shape), { heapMb, timeoutMs, limits });
}

describeHeavy('hostile conditional formats (S17)', () => {
  it('cf-1m-rules: a million rules in one block keep the 100,000 of maxCfRules, build nothing for the rest, and count them in one loss item with one warning', async () => {
    const run = await build('cf-1m-rules', 384, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ cfBlocks: 1, cfRules: 100_000, cfRanges: 1 });
    expect(run.probe.firstWarnings.filter((w) => /maxCfRules/.test(w))).toHaveLength(1);
    expect(run.probe.limitLoss).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'conditional format rule(s) left out', count: 900_000 }]);
  }, 240_000);

  it('cf-1m-blocks: a million blocks of one rule keep the first 100,000, and the ranges of the blocks that lost all their rules cost nothing', async () => {
    const run = await build('cf-1m-blocks', 512, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ cfBlocks: 100_000, cfRules: 100_000, cfRanges: 100_000 });
    expect(run.probe.limitLoss).toMatchObject([{ label: 'conditional format rule(s) left out', count: 900_000 }]);
  }, 240_000);

  it('cf-100k-range-sqref: a hundred thousand ranges in one sqref keep 1,024 and count the rest', async () => {
    const run = await build('cf-100k-range-sqref', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ cfBlocks: 1, cfRules: 1, cfRanges: 1024 });
    expect(run.probe.limitLoss).toMatchObject([{ label: 'conditional format range(s) left out', count: 100_000 - 1024 }]);
  }, 120_000);

  it('cf-1m-range-sqref: a million ranges in one sqref (9 MB of attribute) the same, in a small heap', async () => {
    const run = await build('cf-1m-range-sqref', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ cfBlocks: 1, cfRules: 1, cfRanges: 1024 });
    expect(run.probe.limitLoss).toMatchObject([{ label: 'conditional format range(s) left out', count: 1_000_000 - 1024 }]);
  }, 120_000);

  it('cf-raw-50mb: 3,200 rules of 16,000 characters kept as written keep the 8 Mi characters of maxCfRawChars in all, and leave out the rest (they have nothing but the text)', async () => {
    const run = await build('cf-raw-50mb', 512, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    const sheet = run.probe.sheets[0];
    expect(sheet.cfRawChars).toBeLessThanOrEqual(8 * 1024 * 1024);
    expect(sheet.cfRawChars).toBeGreaterThan(8 * 1024 * 1024 - 20_000);
    expect(sheet.cfRules).toBe(sheet.cfOpaque);
    expect(sheet.cfRules).toBeLessThan(3200);
    expect(run.probe.limitLoss).toMatchObject([{ label: 'conditional format rule(s) not kept as written', count: 3200 - sheet.cfRules }]);
  }, 240_000);

  it('cf-deep-ext: an extension nested a hundred thousand deep is damage the scanner stops at (the block is not closed, so none is kept), and nothing recurses', async () => {
    const run = await build('cf-deep-ext', 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ cfBlocks: 0, cfRules: 0 });
    expect(run.probe.firstWarnings.some((w) => /not well-formed/.test(w))).toBe(true);
  }, 120_000);

  it('cf-1000-prefixes-100k-raw: a root that declares a thousand prefixes, over a hundred thousand rules kept as written, gathers the namespaces once, not for every rule', async () => {
    const run = await build('cf-1000-prefixes-100k-raw', 384, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0].cfRules).toBeGreaterThan(0);
    expect(run.probe.limitLoss?.some((i) => /conditional format/.test(i.label))).toBe(true);
  }, 240_000);
});
