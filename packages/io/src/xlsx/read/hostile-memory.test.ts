import { buildShape, type ShapeName } from './hostile/shapes';
import { DETECT_PROBE, describeHeavy, importInChild, MB, SURVIVED, survived, type ChildOptions, type ChildRun, type Probe } from './hostile/child';

// ---------------------------------------------------------------------------
// Memory is a fact a process proves by surviving: each hostile shape found by review (a part of millions of tiny items, entity-dense
// text, rows without cells, a name or value of megabytes) is built as the smallest zip that makes it, written to a file, and imported
// by `hostile/probe.ts` in a child process whose heap is limited with `--max-old-space-size` (`hostile/child.ts`). A reader that holds more than its
// limit dies with an out-of-memory error, and one that takes more than the (generous) time limit is killed: either fails the test. The
// limits are generous (the shape used to cost several gigabytes, or the process), and nothing is read off the test process's own heap,
// which depends on the Node version and on when the collector ran; the tests assert what the import gave. The old reader's numbers for the same files are in the PR body.
// ---------------------------------------------------------------------------

/** The child of a shape, and the size of its zip. */
async function build(shape: ShapeName, heapMb: number, timeoutMs: number, limits?: ChildOptions['limits'], gc = false): Promise<{ run: ChildRun; zipBytes: number }> {
  const bytes = await buildShape(shape);
  return { run: importInChild(bytes, { heapMb, timeoutMs, limits, gc }), zipBytes: bytes.length };
}

const sheetCount = (r: { probe: { sheets: unknown[] } }): number => r.probe.sheets.length;

type Shape = [shape: ShapeName, heapMb: number, maxZipMb: number, timeoutSeconds: number, check: (p: Probe) => void];

const over = (what: string) => (p: Probe) => {
  expect(p.warnings).toBe(1);
  expect(p.firstWarnings[0]).toMatch(new RegExp(`${what}.* has more than 1000000 (elements|entries) \\(the import limit maxPartElements\\)`));
  expect(p.warningChars).toBeLessThan(300);
  expect(p.limitLoss?.map((i) => [i.id, i.label])).toEqual([['xlsx.package.sizeLimit', 'part(s) over the element limit']]);
};

describeHeavy('hostile workbook-level parts: memory stays bounded by what is kept', () => {
  // (zip sizes are about twice what the deflate output was, so a different zlib does not decide a test; the time limits are 8 to 15 times what a laptop takes)
  const shapes: Shape[] = [
    ['si-5m-tiny', 512, 28, 120, (p) => expect(p.sharedStrings).toBe(5_000_000)],
    ['si-2m', 512, 12, 60, (p) => expect(p.sharedStrings).toBe(2_000_000)],
    ['runs-400k', 512, 2, 60, (p) => expect(p.sharedStrings).toBe(1)],
    ['border-1m', 768, 8, 120, over('xl/styles.xml')],
    ['fill-1m', 768, 8, 120, over('xl/styles.xml')],
    ['font-1m', 768, 8, 120, over('xl/styles.xml')],
    ['dxf-500k', 768, 4, 120, over('xl/styles.xml')],
    ['theme-1m', 768, 8, 120, over('xl/theme/theme1.xml')],
    ['sheet-rels-1m', 768, 12, 120, over('xl/_rels/workbook.xml.rels')],
    ['content-types-1m', 768, 8, 120, over('\\[Content_Types\\].xml')],
  ];

  it.each(shapes)('%s: imports within %i MB of heap, from a zip of at most %i MB', async (shape, heapMb, maxZipMb, timeoutSeconds, check) => {
    const { run, zipBytes } = await build(shape, heapMb, timeoutSeconds * 1000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(zipBytes).toBeLessThan(maxZipMb * MB);
    expect(sheetCount(run)).toBe(1);
    check(run.probe);
  }, 300_000);

  it('defined-names-1m: a million defined names are read (the part is data, not a document over the element budget), within 768 MB', async () => {
    const { run, zipBytes } = await build('defined-names-1m', 768, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(zipBytes).toBeLessThan(12 * MB);
    expect(run.probe.definedNames).toBe(1_000_000);
    expect(run.probe.warnings).toBe(0);
    expect(run.probe.limitLoss).toEqual([]);
  }, 300_000);

  it('defined-names-hostile: repeats, non-names and huge definitions leave one name, within 256 MB', async () => {
    const { run, zipBytes } = await build('defined-names-hostile', 256, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(zipBytes).toBeLessThan(5 * MB);
    expect(run.probe.definedNames).toBe(1);
    expect(sheetCount(run)).toBe(1);
  }, 300_000);

  it('defined-names-150k under a limit of 100,000: the names past it are counted, with one warning and one loss item, and the import goes on', async () => {
    const { run } = await build('defined-names-150k', 256, 60_000, { maxPartElements: 100_000 });
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.definedNames).toBe(100_000);
    expect(sheetCount(run)).toBe(1);
    expect(run.probe.firstWarnings).toEqual(['The workbook has more than 100000 defined names (the import limit maxPartElements); 50000 were not read.']);
    expect(run.probe.limitLoss).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'defined name(s) not kept', count: 50_000, where: ['xl/workbook.xml'] }]);
  }, 120_000);
});

describeHeavy('hostile text: entities, rows, names and values', () => {
  it.each([
    ['entities-42mb', 512],
    ['entities-100mb', 512],
    ['entities-cell-100mb', 512],
  ] as Array<[ShapeName, number]>)('%s: a part of entity-dense text decodes within %i MB of heap (the whole-text replace needed gigabytes)', async (shape, heapMb) => {
    const { run, zipBytes } = await build(shape, heapMb, 300_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(zipBytes).toBeLessThan(4 * MB);
    expect(sheetCount(run)).toBe(1);
    expect(run.probe.warnings).toBe(0);
  }, 400_000);

  it('rows-8x1m: eight sheets of 1,048,576 cell-less rows with heights stay within 1 GB of heap, keep at most maxRows rows, and warn once per sheet', async () => {
    const { run } = await build('rows-8x1m', 1024, 300_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(sheetCount(run)).toBe(8);
    // the first two sheets' rows fit the budget (2 x 1,048,576), the other six are left out with one warning each
    expect(run.probe.warnings).toBe(6);
    expect(run.probe.firstWarnings[0]).toMatch(/^S3: the settings of 1048576 row\(s\) were left out \(the import limit maxRows\)\.$/);
    expect(run.probe.warningChars).toBeLessThan(1_000);
    expect(run.probe.limitLoss).toMatchObject([{ id: 'xlsx.package.sizeLimit', label: 'row(s) with settings left out', count: 6 * 1_048_576, where: ['S3', 'S4', 'S5', 'S6', 'S7'] }]);
  }, 400_000);

  it('name-10mb: a sheet name of 10 MB is cut and its warnings stay small', async () => {
    const { run } = await build('name-10mb', 256, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.warnings).toBe(2);
    expect(run.probe.warningChars).toBeLessThan(1_000);
    expect(run.probe.limitLoss).toMatchObject([{ label: 'sheet name(s) cut at 255 characters', count: 1 }]);
  }, 120_000);

  it('value-1m-digits: a value of a million digits is quoted at 64 characters', async () => {
    const { run } = await build('value-1m-digits', 256, 120_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.warnings).toBe(2);
    expect(run.probe.warningChars).toBeLessThan(500);
  }, 120_000);
});

describeHeavy('elements of unbounded width: attributes past the cap are damage, and a name of megabytes costs its length (review round 6)', () => {
  // 9 million attributes of their own names in 20 MB of zip: an object with that many properties made V8 stop answering (over 300 s of CPU past 2^23);
  // the other parts of the damage (a workbook-level part, namespace declarations) are shown at 2 million: the cap ends the scan at 1,025 whatever follows
  it.each([
    ['attrs-9m-cell', 'The sheet "S" is not well-formed XML; it was read as far as the damage (0 cells).'],
    ['xmlns-2m-cell', 'The sheet "S" is not well-formed XML; it was read as far as the damage (0 cells).'],
  ] as Array<[ShapeName, string]>)('%s: the sheet is read as far as the damage, in seconds and within 768 MB', async (shape, warning) => {
    const { run, zipBytes } = await build(shape, 768, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(zipBytes).toBeLessThan(22 * MB);
    expect(run.probe.firstWarnings).toEqual([warning]);
  }, 200_000);

  it('attrs-2m-styles: a workbook-level part is skipped with a warning and the import goes on', async () => {
    const { run } = await build('attrs-2m-styles', 768, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.firstWarnings).toEqual(['The part xl/styles.xml is not well-formed XML and was skipped.']);
    expect(run.probe.sheets[0].cells).toBe(1);
  }, 200_000);

  it('attrs-2m-workbook: the workbook part is refused as damaged, as any other damage to it is', async () => {
    const { run } = await build('attrs-2m-workbook', 768, 60_000);
    expect(run.status).toBe(1);
    expect(run.signal).toBeNull();
    expect(run.probe).toMatchObject({ errorCode: 'corrupt' });
  }, 200_000);

  it.each(['tagname-20mb', 'attrname-20mb'] as ShapeName[])('%s: one name of 20 million characters is scanned once and kept nowhere', async (shape) => {
    const { run } = await build(shape, 256, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0].cells).toBe(1);
    expect(run.probe.warnings).toBe(0);
  }, 120_000);
});

describeHeavy('hyperlinks and their relationships: the detector looks each up, it does not search for it (review round 6)', () => {
  it('links-120k-external: 120,000 external hyperlinks are detected and read in seconds (the detector took 45 s, quadratic in the links)', async () => {
    const bytes = await buildShape('links-120k-external');
    const run = importInChild(bytes, { heapMb: 512, timeoutMs: 40_000, script: DETECT_PROBE });
    expect(survived(run)).toEqual(SURVIVED);
    const out = run.probe as unknown as { hyperlinks: number; warnings: number; items: unknown[] };
    // the reader's own cap on a sheet's hyperlinks (65,530), with its warning; the detector reports nothing for links that are fine
    expect(out).toMatchObject({ hyperlinks: 65_530, warnings: 1, items: [] });
    // (the time limit of the child, 40 s, is the failure for a search per link: it took 45 s)
  }, 100_000);
});

describeHeavy('comments (S9): bounded in time and memory from a small zip', () => {
  const sum = (p: Probe, key: 'threads' | 'comments'): number => p.sheets.reduce((n, s) => n + s[key], 0);

  // the zip of a hundred thousand notes is built once for the two tests that read it (building is in the jest process, so a run under coverage on a loaded box pays for it twice)
  let notes100k: Promise<Uint8Array> | undefined;
  const notes100kZip = (): Promise<Uint8Array> => (notes100k ??= buildShape('comments-100k'));

  it('comments-100k: a hundred thousand notes are all kept (the default limit), within 768 MB', async () => {
    const bytes = await notes100kZip();
    const run = importInChild(bytes, { heapMb: 768, timeoutMs: 60_000 });
    const zipBytes = bytes.length;
    expect(survived(run)).toEqual(SURVIVED);
    expect(zipBytes).toBeLessThan(4 * MB);
    expect([sum(run.probe, 'threads'), sum(run.probe, 'comments')]).toEqual([100_000, 100_000]);
    expect(run.probe.warnings).toBe(0);
    expect(run.probe.limitLoss).toEqual([]);
  }, 150_000);

  it('comments-text-64mb: 64 MB of text in one note is cut at 32,767 characters and reported, within 512 MB', async () => {
    const { run } = await build('comments-text-64mb', 512, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(sum(run.probe, 'comments')).toBe(1);
    expect(run.probe.limitLoss?.map((i) => [i.label, i.count])).toEqual([['comment(s) cut at 32,767 characters', 1]]);
  }, 150_000);

  it('threaded-200k-loops: 200,000 threaded comments whose parents loop are read in linear time, the ones past the limit reported', async () => {
    const { run } = await build('threaded-200k-loops', 768, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    // a hundred thousand are kept, in two-comment loops: one thread of each pair (the loop's first is promoted to the root)
    expect([sum(run.probe, 'threads'), sum(run.probe, 'comments')]).toEqual([50_000, 100_000]);
    expect(run.probe.limitLoss?.map((i) => [i.label, i.count])).toEqual([['comment(s) not imported', 100_000]]);
    expect(run.probe.warnings).toBeLessThan(5);
  }, 150_000);

  it('comments-1000-sheets-one-part: a comments part that a thousand sheets name is read once', async () => {
    const { run } = await build('comments-1000-sheets-one-part', 768, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(sum(run.probe, 'comments')).toBe(1000);
    expect(run.probe.warnings).toBe(21);
  }, 150_000);

  it('comments-100k: the loss detector looks at a hundred thousand notes in seconds, within 768 MB', async () => {
    const run = importInChild(await notes100kZip(), { heapMb: 768, timeoutMs: 60_000, script: DETECT_PROBE });
    expect(survived(run)).toEqual(SURVIVED);
    expect((run.probe as unknown as { items: unknown[] }).items).toEqual([]);
    // 300 s like the other heavy shapes here: the shape builds in 0.3 s, but a jest run under coverage on a loaded box stalled this test past 150 s once
  }, 300_000);
});

describeHeavy('hyperlinks and filters (S10): bounded in time and memory from a small zip', () => {
  it('links-100k-100rels: 100,000 links over 100 relationships keep 65,530 on the sheet, the rest counted, within 512 MB', async () => {
    const { run } = await build('links-100k-100rels', 512, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0].hyperlinks).toBe(65_530);
    expect(run.probe.warnings).toBe(1);
    expect(run.probe.limitLoss?.map((i) => [i.label, i.count])).toEqual([['merged range(s) and hyperlink(s) left out', 34_470]]);
  }, 150_000);

  it('filter-300k-values: 300,000 values in one column are past the budget: the column is dropped, the filter is incomplete and the cut is reported, within 512 MB', async () => {
    const { run } = await build('filter-300k-values', 512, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ filterColumns: 0, filterValues: 0, filterIncomplete: true });
    expect(run.probe.limitLoss?.map((i) => [i.id, i.label, i.count])).toEqual([['xlsx.package.sizeLimit', 'filter value(s) and sort condition(s) left out', 200_000]]);
    expect(run.probe.warnings).toBe(1);
  }, 150_000);

  it('filter-16384-columns: a filter column for every column of the sheet is kept, within 512 MB', async () => {
    const { run } = await build('filter-16384-columns', 512, 60_000);
    expect(survived(run)).toEqual(SURVIVED);
    expect(run.probe.sheets[0]).toMatchObject({ filterColumns: 16_384, filterValues: 3 * 16_384, filterIncomplete: false });
    expect(run.probe.warnings).toBe(0);
    expect(run.probe.limitLoss).toEqual([]);
  }, 150_000);
});
