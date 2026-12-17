import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { L10_TARGETS } from '../../../../scripts/launch/benchmark';
import {
  buildReport,
  checkRunCount,
  EXPECTED_CHECKSUM,
  FIGURES,
  main,
  MIN_RUNS,
  median,
  parseArgs,
  parseRun,
  range,
  realIo,
  renderSummary,
  summarise,
  type Io,
  type Run,
  type Runner,
} from '../../../../scripts/launch/l10-ci';

const runner: Runner = { os: 'Linux 6 x64', cpus: 4, cpuModel: 'cpu', memoryMb: 16000, node: '22.0.0', runId: '7', image: 'img' };
const line = (o: Record<string, unknown> = {}): string =>
  JSON.stringify({ mode: 'worker', ms: 3000, longestTaskMs: 40, peakRssMb: 560, usedWorker: true, compiled: true, checksum: EXPECTED_CHECKSUM, ...o });
const runs = (xs: Array<Partial<Run>>): Run[] => xs.map((x) => ({ openMs: 3000, longestTaskMs: 40, peakRssMb: 560, ...x }));

interface Fake {
  io: Io;
  logs: string[];
  reports: Array<[string, string]>;
  summaries: Array<[string, string]>;
  benched: string[];
}
function fake(outputs: Array<{ stdout: string; status: number | null }>): Fake {
  const f: Fake = { logs: [], reports: [], summaries: [], benched: [], io: undefined as unknown as Io };
  let i = 0;
  f.io = {
    bench: (file) => {
      f.benched.push(file);
      return outputs[i++];
    },
    runner: () => runner,
    writeReport: (file, text) => f.reports.push([file, text]),
    appendSummary: (file, text) => f.summaries.push([file, text]),
    log: (t) => f.logs.push(t),
  };
  return f;
}
const ok = (o: Record<string, unknown> = {}): { stdout: string; status: number } => ({ stdout: `warming up\n${line(o)}\n`, status: 0 });

describe('median and range', () => {
  it('median of an odd count is the middle value of the sorted runs, not of the runs as given', () => {
    expect(median([5, 1, 3])).toBe(3);
    expect(median([9, 1, 2, 8, 5])).toBe(5);
  });
  it('median of an even count is the mean of the two middle values', () => {
    expect(median([4, 1, 3, 2])).toBe(2.5);
  });
  it('median does not reorder its argument', () => {
    const xs = [3, 1, 2];
    median(xs);
    expect(xs).toEqual([3, 1, 2]);
  });
  it('median of one run is that run', () => {
    expect(median([7])).toBe(7);
  });
  it('median and range of no runs are refused', () => {
    expect(() => median([])).toThrow('the median of no runs');
    expect(() => range([])).toThrow('the range of no runs');
  });
  it('range is the smallest and the largest', () => {
    expect(range([4, 9, 2, 7])).toEqual({ min: 2, max: 9 });
    expect(range([5])).toEqual({ min: 5, max: 5 });
  });
});

describe('parseRun', () => {
  it('reads the three figures from the bench line (open is `ms`)', () => {
    expect(parseRun(line({ ms: 2500, longestTaskMs: 41, peakRssMb: 555 }), 0)).toEqual({ openMs: 2500, longestTaskMs: 41, peakRssMb: 555 });
  });
  it('refuses a line that is not JSON, or JSON that is not an object', () => {
    expect(() => parseRun('not json', 0)).toThrow('run 1: the bench did not print a line of JSON');
    expect(() => parseRun('null', 2)).toThrow('run 3: the bench did not print a line of JSON');
  });
  it('refuses a missing checksum and names it as missing', () => {
    const raw = JSON.parse(line()) as Record<string, unknown>;
    delete raw.checksum;
    expect(() => parseRun(JSON.stringify(raw), 0)).toThrow('run 1: the checksum is missing');
  });
  it('the checksum is the one of the model of the 1M-cell file', () => {
    expect(EXPECTED_CHECKSUM).toBe('6384b99e5cfb4e8f');
  });
  it('refuses a checksum that differs by one digit', () => {
    expect(() => parseRun(line({ checksum: '6384b99e5cfb4e8e' }), 1)).toThrow(`run 2: the checksum 6384b99e5cfb4e8e is not ${EXPECTED_CHECKSUM}`);
  });
  it('refuses a run the worker did not read', () => {
    expect(() => parseRun(line({ usedWorker: false }), 0)).toThrow('the worker did not read the file');
    expect(() => parseRun(line({ usedWorker: undefined }), 0)).toThrow('the worker did not read the file');
  });
  it('refuses a run that is not of the compiled build', () => {
    expect(() => parseRun(line({ compiled: false }), 0)).toThrow('not of the compiled build');
    expect(() => parseRun(line({ compiled: undefined }), 0)).toThrow('not of the compiled build');
  });
  it.each([
    ['ms', 'ms'],
    ['longestTaskMs', 'longestTaskMs'],
    ['peakRssMb', 'peakRssMb'],
  ])('refuses %s when it is missing, a string, zero, negative or not finite', (field) => {
    for (const bad of [undefined, '12', 0, -1, null]) expect(() => parseRun(line({ [field]: bad }), 0)).toThrow(`the figure ${field} is missing or is not a positive number`);
    expect(() => parseRun(line().replace(new RegExp(`("${field}":)[0-9.]+`), '$11e999'), 0)).toThrow(field);
  });
});

describe('summarise and the verdict', () => {
  it('bars are the launch bars of L10_TARGETS, in the order longest task, open, RSS', () => {
    expect(FIGURES.map((f) => [f.key, f.bar])).toEqual([
      ['longestTaskMs', L10_TARGETS.longestTaskMs],
      ['openMs', L10_TARGETS.openMs],
      ['peakRssMb', L10_TARGETS.peakRssMb],
    ]);
    expect(L10_TARGETS).toEqual({ longestTaskMs: 200, openMs: 5000, peakRssMb: 600 });
  });
  it('a median exactly at its bar is met; one above is not (the bars are not loosened)', () => {
    for (const [key, bar] of [['longestTaskMs', 200], ['openMs', 5000], ['peakRssMb', 600]] as const) {
      expect(buildReport(runs([{ [key]: bar }]), runner).met).toBe(true);
      expect(buildReport(runs([{ [key]: bar + 1 }]), runner).met).toBe(false);
    }
  });
  it('the verdict is of the median, not of the worst run or the best', () => {
    const underBar = runs([{ peakRssMb: 500 }, { peakRssMb: 590 }, { peakRssMb: 595 }, { peakRssMb: 900 }, { peakRssMb: 910 }]);
    expect(summarise(underBar).find((f) => f.key === 'peakRssMb')).toMatchObject({ median: 595, min: 500, max: 910, margin: 5, met: true });
    const over = runs([{ peakRssMb: 500 }, { peakRssMb: 510 }, { peakRssMb: 610 }, { peakRssMb: 620 }, { peakRssMb: 630 }]);
    expect(summarise(over).find((f) => f.key === 'peakRssMb')).toMatchObject({ median: 610, margin: -10, met: false });
  });
  it('one figure over its bar fails the whole report and only that figure is marked', () => {
    const report = buildReport(runs([{ openMs: 5200 }]), runner);
    expect(report.met).toBe(false);
    expect(report.figures.map((f) => f.met)).toEqual([true, false, true]);
  });
  it('the report carries every run, the checksum and the runner', () => {
    const report = buildReport(runs([{ openMs: 1 }, { openMs: 2 }]), runner);
    expect(report.runs).toHaveLength(2);
    expect(report.checksum).toBe(EXPECTED_CHECKSUM);
    expect(report.runner).toBe(runner);
  });
  it('no runs are refused', () => {
    expect(() => summarise([])).toThrow('no runs to summarise');
  });
});

describe('renderSummary', () => {
  it('states the verdict, each figure with its margin, each run and the runner', () => {
    const text = renderSummary(buildReport(runs([{ openMs: 5100 }, { openMs: 5200 }, { openMs: 5300 }]), runner));
    expect(text).toContain('### L10: 1,000,000-cell open, compiled build, Node 22.0.0');
    expect(text).toContain('Verdict: **not met** (medians of 3 runs');
    expect(text).toContain('| open end to end | 5,000 ms | 5,200 ms | 5,100 | 5,300 | -200 ms | not met |');
    expect(text).toContain('| longest main-thread task | 200 ms | 40 ms | 40 | 40 | 160 ms | met |');
    expect(text).toContain('| 3 | 5,300 | 40 | 560 |');
    expect(text).toContain('Runner: Linux 6 x64, 4 CPUs (cpu), 16,000 MB memory, Node 22.0.0, image img, run 7');
  });
  it('says met when every median is within its bar, and leaves out an image and a run id it does not have', () => {
    const text = renderSummary(buildReport(runs([{}]), { ...runner, image: undefined, runId: undefined }));
    expect(text).toContain('Verdict: **met**');
    expect(text).toContain('Node 22.0.0\n');
    expect(text).not.toContain('image');
    expect(text).not.toContain(', run ');
  });
});

describe('parseArgs', () => {
  it('takes the file, the runs and the outputs', () => {
    expect(parseArgs(['--file', 'f.xlsx', '--runs', '6', '--report-out', 'r.json', '--summary-out', 's.md'])).toEqual({ file: 'f.xlsx', runs: 6, reportOut: 'r.json', summaryOut: 's.md' });
  });
  it('defaults to five runs', () => {
    expect(parseArgs(['--file', 'f']).runs).toBe(5);
  });
  it('refuses a missing file, a missing value, an unknown flag and a bad count', () => {
    expect(() => parseArgs([])).toThrow('--file is needed');
    expect(() => parseArgs(['--file'])).toThrow('--file needs a value');
    expect(() => parseArgs(['--file', 'f', '--bogus', '1'])).toThrow('unknown argument --bogus');
    expect(() => parseArgs(['--file', 'f', '--runs', '5.5'])).toThrow('--runs must be an integer');
    expect(() => parseArgs(['--file', 'f', '--runs', 'x'])).toThrow('--runs must be an integer');
  });
  it('refuses fewer than five runs at the command line, by name, and accepts five and six', () => {
    expect(() => parseArgs(['--file', 'f', '--runs', '0'])).toThrow('--runs must be at least 5: a median of 0 runs is not evidence of the bar');
    expect(() => parseArgs(['--file', 'f', '--runs', '1'])).toThrow('--runs must be at least 5: a median of 1 run is not evidence of the bar');
    expect(() => parseArgs(['--file', 'f', '--runs', '4'])).toThrow('--runs must be at least 5: a median of 4 runs is not evidence of the bar');
    expect(() => parseArgs(['--file', 'f', '--runs', '-5'])).toThrow('--runs must be at least 5');
    expect(parseArgs(['--file', 'f', '--runs', '5']).runs).toBe(5);
    expect(parseArgs(['--file', 'f', '--runs', '6']).runs).toBe(6);
  });
});

describe('checkRunCount', () => {
  it('the fewest runs is five, and the count is decided at five exactly', () => {
    expect(MIN_RUNS).toBe(5);
    for (const count of [0, 1, 4]) expect(() => checkRunCount(count)).toThrow(`--runs must be at least ${MIN_RUNS}`);
    expect(() => checkRunCount(5)).not.toThrow();
    expect(() => checkRunCount(6)).not.toThrow();
    expect(() => checkRunCount(NaN)).toThrow('--runs must be an integer');
  });
  it('the pure functions still take a small array (the count is checked at the command line, not in them)', () => {
    expect(buildReport(runs([{}]), runner).runs).toHaveLength(1);
    expect(summarise(runs([{}, {}]))[0].values).toHaveLength(2);
  });
});

describe('main', () => {
  it('runs the bench once per run on the file, writes the report and the summary, and exits 0 within the bars', () => {
    const f = fake([ok(), ok({ ms: 3100 }), ok({ ms: 2900 }), ok({ ms: 3000 }), ok({ ms: 3000 })]);
    expect(main(['--file', 'x.xlsx', '--runs', '5', '--report-out', 'r.json', '--summary-out', 's.md'], f.io)).toBe(0);
    expect(f.benched).toEqual(Array(5).fill('x.xlsx'));
    expect(f.reports).toHaveLength(1);
    expect(f.reports[0][0]).toBe('r.json');
    const written = JSON.parse(f.reports[0][1]) as { met: boolean; runs: Run[]; figures: Array<{ key: string; median: number }> };
    expect(written.met).toBe(true);
    expect(written.runs.map((r) => r.openMs)).toEqual([3000, 3100, 2900, 3000, 3000]);
    expect(written.figures.find((x) => x.key === 'openMs')?.median).toBe(3000);
    expect(f.summaries).toEqual([['s.md', expect.stringContaining('Verdict: **met**')]]);
  });
  it('exits 1 when a median is over its bar, and still writes the report and the summary', () => {
    const f = fake([ok({ peakRssMb: 650 }), ok({ peakRssMb: 640 }), ok({ peakRssMb: 700 }), ok({ peakRssMb: 500 }), ok({ peakRssMb: 500 })]);
    expect(main(['--file', 'x', '--runs', '5', '--report-out', 'r.json', '--summary-out', 's.md'], f.io)).toBe(1);
    expect(f.reports).toHaveLength(1);
    expect(f.summaries[0][1]).toContain('Verdict: **not met**');
  });
  it('writes neither file when none is asked for', () => {
    const f = fake([ok(), ok(), ok(), ok(), ok()]);
    expect(main(['--file', 'x', '--runs', '5'], f.io)).toBe(0);
    expect(f.reports).toEqual([]);
    expect(f.summaries).toEqual([]);
  });
  it('a checksum mismatch on any run exits 1 with no report, and the summary says not met', () => {
    const f = fake([ok(), ok({ checksum: 'deadbeefdeadbeef' }), ok()]);
    expect(main(['--file', 'x', '--runs', '5', '--report-out', 'r.json', '--summary-out', 's.md'], f.io)).toBe(1);
    expect(f.benched).toHaveLength(2);
    expect(f.reports).toEqual([]);
    expect(f.summaries[0][1]).toContain('Verdict: **not met** (no figure: run 2: the checksum deadbeefdeadbeef is not');
  });
  it('a bench that exits non-zero, or is killed, exits 1 with the status named', () => {
    expect(main(['--file', 'x', '--runs', '5'], fake([{ stdout: line(), status: 3 }]).io)).toBe(1);
    const f = fake([{ stdout: '', status: null }]);
    expect(main(['--file', 'x', '--runs', '5'], f.io)).toBe(1);
    expect(f.logs).toContain('run 1: the bench exited with status null');
  });
  it('a bench that printed nothing is refused', () => {
    const f = fake([{ stdout: '', status: 0 }]);
    expect(main(['--file', 'x', '--runs', '5'], f.io)).toBe(1);
    expect(f.logs).toContain('run 1: the bench did not print a line of JSON');
  });
  it('a missing figure exits 1 (no zero is made up for it)', () => {
    const f = fake([{ stdout: line({ peakRssMb: undefined }), status: 0 }]);
    expect(main(['--file', 'x', '--runs', '5', '--summary-out', 's.md'], f.io)).toBe(1);
    expect(f.summaries[0][1]).toContain('peakRssMb is missing');
  });
  it('fewer than five runs is a bad command line: exit 2, nothing run, nothing written', () => {
    for (const count of ['0', '1', '4']) {
      const f = fake([ok(), ok(), ok(), ok()]);
      expect(main(['--file', 'x', '--runs', count, '--report-out', 'r.json', '--summary-out', 's.md'], f.io)).toBe(2);
      expect(f.benched).toEqual([]);
      expect(f.reports).toEqual([]);
      expect(f.logs).toEqual([expect.stringContaining('--runs must be at least 5')]);
    }
    const f = fake([ok(), ok(), ok(), ok(), ok(), ok()]);
    expect(main(['--file', 'x', '--runs', '6'], f.io)).toBe(0);
    expect(f.benched).toHaveLength(6);
  });
  it('a bad command line exits 2 and runs nothing', () => {
    const f = fake([]);
    expect(main([], f.io)).toBe(2);
    expect(f.benched).toEqual([]);
    expect(f.logs).toEqual(['--file is needed']);
  });
});

describe('realIo', () => {
  let dir: string;
  beforeEach(() => {
    dir = mkdtempSync(path.join(tmpdir(), 'l10-ci-'));
  });
  afterEach(() => rmSync(dir, { recursive: true, force: true }));

  it('runs the bench script of the root with the checksum switch and the 6000 MB heap flag, on the file, in the worker mode', () => {
    mkdirSync(path.join(dir, 'scripts/xlsx-fidelity'), { recursive: true });
    writeFileSync(
      path.join(dir, 'scripts/xlsx-fidelity/bench-open-compiled.mjs'),
      'console.log(JSON.stringify({ argv: process.argv.slice(2), checksum: process.env.SPINDLE_BENCH_CHECKSUM, heap: process.execArgv }));',
    );
    const result = realIo(dir).bench('the.xlsx');
    expect(result.status).toBe(0);
    expect(JSON.parse(result.stdout)).toEqual({ argv: ['the.xlsx', 'worker'], checksum: '1', heap: ['--max-old-space-size=6000'] });
  });
  it('reports a bench that cannot be run as a failure with no output', () => {
    const result = realIo(dir).bench('the.xlsx');
    expect(result.status).not.toBe(0);
    expect(result.stdout).toBe('');
  });
  it('describes the runner it runs on', () => {
    const was = [process.env.GITHUB_RUN_ID, process.env.ImageVersion];
    process.env.GITHUB_RUN_ID = '123';
    process.env.ImageVersion = '20260101.1';
    try {
      const r = realIo(dir).runner();
      expect(r).toMatchObject({ node: process.versions.node, runId: '123', image: '20260101.1' });
      expect(r.cpus).toBeGreaterThan(0);
      expect(r.memoryMb).toBeGreaterThan(0);
      expect(r.os).toContain(process.arch);
      expect(r.cpuModel.length).toBeGreaterThan(0);
    } finally {
      for (const [k, v] of [['GITHUB_RUN_ID', was[0]], ['ImageVersion', was[1]]] as const) {
        if (v === undefined) delete process.env[k];
        else process.env[k] = v;
      }
    }
  });
  it('writes the report whole, and appends to the summary after what is there', () => {
    const io = realIo(dir);
    io.writeReport(path.join(dir, 'r.json'), '{}\n');
    expect(readFileSync(path.join(dir, 'r.json'), 'utf8')).toBe('{}\n');
    writeFileSync(path.join(dir, 's.md'), 'before\n');
    io.appendSummary(path.join(dir, 's.md'), 'after');
    expect(readFileSync(path.join(dir, 's.md'), 'utf8')).toBe('before\nafter\n');
    expect(existsSync(path.join(dir, 'r.json'))).toBe(true);
  });
  it('logs to the console', () => {
    const spy = jest.spyOn(console, 'log').mockImplementation(() => undefined);
    try {
      realIo(dir).log('hello');
      expect(spy).toHaveBeenCalledWith('hello');
    } finally {
      spy.mockRestore();
    }
  });
});
