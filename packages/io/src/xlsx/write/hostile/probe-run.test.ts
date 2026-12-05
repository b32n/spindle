import { benchModel, SHAPES } from './shapes';
import { probeMain, runProbe } from './probe-run';

// The child process of the writer's memory test, run in this process at a thousandth of the size: what it reports, and the wrapper that reads `process.argv`.

describe('runProbe', () => {
  it.each(SHAPES)('%s: exports the shape and reports the size, the warnings and the validator for the small shapes, the same bytes twice', async (shape) => {
    const result = await runProbe(shape, true, 0.001);
    expect(result).toMatchObject({ shape, identical: true });
    expect(result.bytes).toBeGreaterThan(0);
    expect(result.peakRssMb).toBeGreaterThan(0);
    expect(result.ms).toBeGreaterThanOrEqual(0);
    // only the shapes small enough for the validator are validated, and what it finds is nothing
    expect(result.problems).toEqual(['empty', 'huge-texts', 'links-100k', 'notes-and-threads'].includes(shape) ? [] : undefined);
  });

  it('reports the warnings the writer gives for a shape that has something to say (texts over Excel\'s limit), which are the lines `onWarning` was called with', async () => {
    const result = await runProbe('huge-texts', false, 0.01);
    expect(result.warnings).toEqual(["1 text(s) were cut at Excel's limit of 32,767 characters."]);
    expect(result.problems).toEqual([]);
    expect((await runProbe('empty', false)).warnings).toEqual([]);
  });

  it('exports once when it is not asked twice, and refuses a shape it does not know', async () => {
    expect((await runProbe('empty', false)).identical).toBeUndefined();
    await expect(runProbe('nothing', false)).rejects.toThrow('unknown shape nothing');
    await expect(runProbe(undefined, false)).rejects.toThrow('unknown shape undefined');
  });
});

describe('probeMain', () => {
  it('prints one line of JSON for a shape, and does not exit', async () => {
    const lines: string[] = [];
    const exit = jest.fn();
    await probeMain(['empty', 'twice'], (l) => lines.push(l), exit, 0.001);
    expect(lines).toHaveLength(1);
    expect(JSON.parse(lines[0])).toMatchObject({ shape: 'empty', identical: true, warnings: [] });
    expect(exit).not.toHaveBeenCalled();
  });

  it('prints the error as a line and exits with 1 for a shape it does not know', async () => {
    const lines: string[] = [];
    const exit = jest.fn();
    await probeMain(['nope'], (l) => lines.push(l), exit);
    expect(JSON.parse(lines[0])).toEqual({ error: 'Error: unknown shape nope', stack: expect.stringContaining('unknown shape nope') });
    expect(exit).toHaveBeenCalledWith(1);
  });
});

describe('probe.ts, the wrapper of the child process', () => {
  const load = (args: string[]): Promise<void> => {
    const argv = process.argv;
    process.argv = [argv[0], 'probe.ts', ...args];
    return new Promise<void>((done) => {
      jest.spyOn(console, 'log').mockImplementation(() => done());
      void jest.isolateModulesAsync(async () => {
        await import('./probe');
      });
    }).finally(() => {
      process.argv = argv;
    });
  };

  afterEach(() => jest.restoreAllMocks());

  it('reads the shape from the arguments and prints the result', async () => {
    await load(['empty', 'twice']);
    const log = console.log as unknown as jest.Mock;
    expect(JSON.parse(log.mock.calls[0][0])).toMatchObject({ shape: 'empty', identical: true });
  });

  it('exits with the status 1 for an unknown shape', async () => {
    const exit = jest.spyOn(process, 'exit').mockImplementation((() => undefined) as never);
    await load(['unknown']);
    await new Promise((r) => setImmediate(r));
    expect(exit).toHaveBeenCalledWith(1);
  });
});

describe('benchModel', () => {
  it('makes the cells of four kinds in ten columns, and gives each a look when looks are asked for', () => {
    const cells = benchModel(40, 20).sheets[0].cells;
    expect(cells.size).toBe(40);
    expect(cells.get('0:0')).toEqual({ value: 0, style: { bold: true, fontSize: 8, backgroundColor: '#100000' } });
    expect(cells.get('0:1')).toMatchObject({ value: 'text 1' });
    expect(cells.get('0:2')).toMatchObject({ value: 3, formula: 'A1*1.5' });
    expect(cells.get('0:3')).toMatchObject({ value: false });
    expect(cells.get('3:9')).toMatchObject({ value: false, style: { bold: false } });
  });
  it('gives no look when there are none', () => {
    for (const cell of benchModel(8, 0).sheets[0].cells.values()) expect(cell.style).toBeUndefined();
  });
});
