import { buildShape, type ShapeName } from './hostile/shapes';
import { describeHeavy, importInChild, SURVIVED, survived } from './hostile/child';

// ---------------------------------------------------------------------------
// Kept content (S15) follows relationships from the elements a sheet keeps, and a file chooses how many there are, how deep they go and who names them.
// Each shape is imported in a child process with a limited heap and a time limit (see `hostile-memory.test.ts`): surviving is the fact; the test asserts
// what the import gave (parts kept, what was left out and counted), which does not vary by machine.
// ---------------------------------------------------------------------------

const run = async (shape: ShapeName, heapMb = 256, timeoutMs = 60_000) => importInChild(await buildShape(shape), { heapMb, timeoutMs });

describeHeavy('hostile kept content', () => {
  it('opaque-19k-parts: one element that reaches 19,000 parts is left out whole, as a counted limit, in time and memory that do not grow with it', async () => {
    const r = await run('opaque-19k-parts');
    expect(survived(r)).toEqual(SURVIVED);
    // (the 18,700 parts the walk never reached are told as orphans: nothing kept names them, and they are counted, 200 told one by one)
    expect(r.probe.opaque).toMatchObject({ parts: 0, bytes: 0, fragments: 0 });
    expect(r.probe.opaque.dropped).toBeGreaterThan(18_000);
    expect(r.probe.limitLoss).toEqual([expect.objectContaining({ id: 'xlsx.package.sizeLimit', label: expect.stringContaining('kept as written'), count: 1 })]);
    expect(r.probe.firstWarnings.some((w) => /more than 256 parts/.test(w))).toBe(true);
  }, 120_000);

  it('opaque-chain-5000: a chain of 5,000 relationships is followed 8 deep and no further, the element left out whole', async () => {
    const r = await run('opaque-chain-5000');
    expect(survived(r)).toEqual(SURVIVED);
    expect(r.probe.opaque.parts).toBe(0);
    expect(r.probe.limitLoss).toEqual([expect.objectContaining({ count: 1 })]);
    expect(r.probe.firstWarnings.some((w) => /levels deep/.test(w))).toBe(true);
  }, 120_000);

  it('opaque-complete-graph-1500: 1,500 parts that all name each other (2,250,000 relationships) cost what the budgets allow and the element is left out whole', async () => {
    const r = await run('opaque-complete-graph-1500', 384, 90_000);
    expect(survived(r)).toEqual(SURVIVED);
    expect(r.probe.opaque.parts).toBe(0);
    expect(r.probe.limitLoss?.length).toBeGreaterThan(0);
  }, 180_000);

  it('opaque-1000-sheets-one-drawing: a part 1,000 sheets name belongs to the first, and the 999 others are counted, 200 of them told one by one', async () => {
    const r = await run('opaque-1000-sheets-one-drawing', 384, 90_000);
    expect(survived(r)).toEqual(SURVIVED);
    expect(r.probe.opaque).toMatchObject({ parts: 1, dropped: 999, fragments: 1 });
    expect(r.probe.warnings).toBeLessThan(60);
  }, 180_000);

  it('opaque-entity-bomb: a kept drawing with nested entities (10^8 at &e8;) is left out and told, not written back, and the import stays small and quick', async () => {
    const r = await run('opaque-entity-bomb', 128, 30_000);
    expect(survived(r)).toEqual(SURVIVED);
    expect(r.probe.opaque).toMatchObject({ parts: 0, bytes: 0, fragments: 0, dropped: 1 });
    expect(r.probe.firstWarnings.some((w) => /document type declaration/.test(w))).toBe(true);
  }, 60_000);

  it.each([
    ['opaque-doctype-system', /document type declaration/],
    ['opaque-doctype-public', /document type declaration/],
    ['opaque-entity-external', /document type declaration/],
    ['opaque-entity-parameter', /document type declaration/],
    ['opaque-processing-instruction', /processing instruction/],
    ['opaque-deep-nesting', /not well-formed/],
    ['opaque-many-attributes', /not well-formed/],
  ] as const)('%s: a kept drawing with that markup is left out and told, in a child with a small heap and a time limit', async (shape, why) => {
    const r = await run(shape, 128, 30_000);
    expect(survived(r)).toEqual(SURVIVED);
    expect(r.probe.opaque).toMatchObject({ parts: 0, bytes: 0, fragments: 0, dropped: 1 });
    expect(r.probe.firstWarnings.some((w) => why.test(w))).toBe(true);
  }, 60_000);
});
