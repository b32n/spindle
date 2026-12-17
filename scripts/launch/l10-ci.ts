/**
 * The CI measurement of launch row L10 (the 1,000,000-cell open): runs of the compiled bench, their median and range, the verdict against the bars.
 *
 *   tsx scripts/launch/l10-ci.ts --file DIR/perf-100k-x-10.xlsx [--runs 5] [--report-out FILE.json] [--summary-out FILE.md]
 *
 * Each run is a fresh process of `node --max-old-space-size=6000 scripts/xlsx-fidelity/bench-open-compiled.mjs FILE worker` with `SPINDLE_BENCH_CHECKSUM=1`; a run
 * whose checksum is not the one of the model the file must give, that did not read the file in the worker, or that lacks a figure, fails the job. The bars are
 * `L10_TARGETS` of `benchmark.ts`, applied to the median of the runs; nothing here loosens, rounds or softens them. The exit status is 0 only when every median is
 * within its bar.
 */
import { spawnSync } from 'node:child_process';
import { appendFileSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { L10_TARGETS } from './benchmark';

/** The checksum of the model of `perf-100k-x-10` (`SPINDLE_BENCH_CHECKSUM=1`): the same on every build that makes the same cells. */
export const EXPECTED_CHECKSUM = '6384b99e5cfb4e8f';

export const DEFAULT_RUNS = 5;

/** The fewest runs a median of the job may be taken over: a workflow edit cannot make the median of one run pass (the pure functions below take any count). */
export const MIN_RUNS = 5;

export interface Run {
  openMs: number;
  longestTaskMs: number;
  peakRssMb: number;
}

export type FigureKey = keyof Run;

export const FIGURES: readonly { key: FigureKey; name: string; unit: string; bar: number }[] = [
  { key: 'longestTaskMs', name: 'longest main-thread task', unit: 'ms', bar: L10_TARGETS.longestTaskMs },
  { key: 'openMs', name: 'open end to end', unit: 'ms', bar: L10_TARGETS.openMs },
  { key: 'peakRssMb', name: 'peak process RSS', unit: 'MB', bar: L10_TARGETS.peakRssMb },
];

export interface Summary {
  key: FigureKey;
  name: string;
  unit: string;
  bar: number;
  values: number[];
  median: number;
  min: number;
  max: number;
  /** bar minus median: negative when the bar is missed. */
  margin: number;
  met: boolean;
}

export interface Runner {
  os: string;
  cpus: number;
  cpuModel: string;
  memoryMb: number;
  node: string;
  runId?: string;
  image?: string;
}

export interface Report {
  runner: Runner;
  checksum: string;
  runs: Run[];
  figures: Summary[];
  met: boolean;
}

export function median(values: readonly number[]): number {
  if (values.length === 0) throw new Error('the median of no runs');
  const sorted = [...values].sort((a, b) => a - b);
  const mid = sorted.length >> 1;
  return sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

export function range(values: readonly number[]): { min: number; max: number } {
  if (values.length === 0) throw new Error('the range of no runs');
  return { min: Math.min(...values), max: Math.max(...values) };
}

/** One run from the line of JSON the bench printed; an error that names what is wrong when the line is not a complete, valid run of the file. */
export function parseRun(line: string, index: number): Run {
  const at = `run ${index + 1}`;
  let raw: Record<string, unknown>;
  try {
    raw = JSON.parse(line) as Record<string, unknown>;
  } catch {
    throw new Error(`${at}: the bench did not print a line of JSON`);
  }
  if (raw === null || typeof raw !== 'object') throw new Error(`${at}: the bench did not print a line of JSON`);
  if (raw.checksum === undefined) throw new Error(`${at}: the checksum is missing`);
  if (raw.checksum !== EXPECTED_CHECKSUM) throw new Error(`${at}: the checksum ${String(raw.checksum)} is not ${EXPECTED_CHECKSUM}`);
  if (raw.usedWorker !== true) throw new Error(`${at}: the worker did not read the file`);
  if (raw.compiled !== true) throw new Error(`${at}: the run was not of the compiled build`);
  const run: Partial<Run> = {};
  for (const [key, field] of [['openMs', 'ms'], ['longestTaskMs', 'longestTaskMs'], ['peakRssMb', 'peakRssMb']] as const) {
    const v = raw[field];
    if (typeof v !== 'number' || !Number.isFinite(v) || v <= 0) throw new Error(`${at}: the figure ${field} is missing or is not a positive number`);
    run[key] = v;
  }
  return run as Run;
}

export function summarise(runs: readonly Run[]): Summary[] {
  if (runs.length === 0) throw new Error('no runs to summarise');
  return FIGURES.map(({ key, name, unit, bar }) => {
    const values = runs.map((r) => r[key]);
    const med = median(values);
    return { key, name, unit, bar, values, median: med, ...range(values), margin: bar - med, met: med <= bar };
  });
}

export function buildReport(runs: readonly Run[], runner: Runner): Report {
  const figures = summarise(runs);
  return { runner, checksum: EXPECTED_CHECKSUM, runs: [...runs], figures, met: figures.every((f) => f.met) };
}

const n = (v: number): string => v.toLocaleString('en-US', { maximumFractionDigits: 1 });

export function renderSummary(report: Report): string {
  const r = report.runner;
  const lines = [
    `### L10: 1,000,000-cell open, compiled build, Node ${r.node}`,
    '',
    `Verdict: **${report.met ? 'met' : 'not met'}** (medians of ${report.runs.length} runs, each a fresh process, checksum ${report.checksum} on every run)`,
    '',
    '| figure | bar | median | min | max | margin to the bar | verdict |',
    '| --- | ---: | ---: | ---: | ---: | ---: | --- |',
    ...report.figures.map((f) => `| ${f.name} | ${n(f.bar)} ${f.unit} | ${n(f.median)} ${f.unit} | ${n(f.min)} | ${n(f.max)} | ${n(f.margin)} ${f.unit} | ${f.met ? 'met' : 'not met'} |`),
    '',
    '| run | open ms | longest task ms | peak RSS MB |',
    '| ---: | ---: | ---: | ---: |',
    ...report.runs.map((x, i) => `| ${i + 1} | ${n(x.openMs)} | ${n(x.longestTaskMs)} | ${n(x.peakRssMb)} |`),
    '',
    `Runner: ${r.os}, ${r.cpus} CPUs (${r.cpuModel}), ${n(r.memoryMb)} MB memory, Node ${r.node}${r.image === undefined ? '' : `, image ${r.image}`}${r.runId === undefined ? '' : `, run ${r.runId}`}`,
    '',
  ];
  return lines.join('\n');
}

export interface Io {
  /** One fresh process of the compiled bench on `file`: what it printed on stdout (its last line is the report) and its exit status. */
  bench: (file: string) => { stdout: string; status: number | null };
  runner: () => Runner;
  writeReport: (file: string, text: string) => void;
  appendSummary: (file: string, text: string) => void;
  log: (text: string) => void;
}

/** An error that names the count when `count` is not an integer of at least `MIN_RUNS`. */
export function checkRunCount(count: number): void {
  if (!Number.isInteger(count)) throw new Error('--runs must be an integer');
  if (count < MIN_RUNS) throw new Error(`--runs must be at least ${MIN_RUNS}: a median of ${count} run${count === 1 ? '' : 's'} is not evidence of the bar`);
}

export function parseArgs(argv: readonly string[]): { file: string; runs: number; reportOut?: string; summaryOut?: string } {
  const out: { file?: string; runs: number; reportOut?: string; summaryOut?: string } = { runs: DEFAULT_RUNS };
  for (let i = 0; i < argv.length; i += 2) {
    const value = argv[i + 1];
    if (value === undefined) throw new Error(`${argv[i]} needs a value`);
    if (argv[i] === '--file') out.file = value;
    else if (argv[i] === '--runs') out.runs = Number(value);
    else if (argv[i] === '--report-out') out.reportOut = value;
    else if (argv[i] === '--summary-out') out.summaryOut = value;
    else throw new Error(`unknown argument ${argv[i]}`);
  }
  if (out.file === undefined) throw new Error('--file is needed');
  checkRunCount(out.runs);
  return { file: out.file, runs: out.runs, reportOut: out.reportOut, summaryOut: out.summaryOut };
}

/** Runs the bench `runs` times (at least `MIN_RUNS`, checked with the command line) and judges it; 0 when every median is within its bar, 1 when a bar is missed or a run is invalid, 2 for a bad command line. */
export function main(argv: readonly string[], io: Io): number {
  let args: ReturnType<typeof parseArgs>;
  try {
    args = parseArgs(argv);
  } catch (e) {
    io.log((e as Error).message);
    return 2;
  }
  const runs: Run[] = [];
  try {
    for (let i = 0; i < args.runs; i++) {
      const { stdout, status } = io.bench(args.file);
      if (status !== 0) throw new Error(`run ${i + 1}: the bench exited with status ${String(status)}`);
      const printed = stdout.trim().split('\n');
      runs.push(parseRun(printed[printed.length - 1], i));
      io.log(`run ${i + 1}: ${JSON.stringify(runs[i])}`);
    }
  } catch (e) {
    const message = (e as Error).message;
    io.log(message);
    if (args.summaryOut !== undefined) io.appendSummary(args.summaryOut, `### L10: 1,000,000-cell open\n\nVerdict: **not met** (no figure: ${message})\n`);
    return 1;
  }
  const report = buildReport(runs, io.runner());
  const text = renderSummary(report);
  io.log(text);
  if (args.reportOut !== undefined) io.writeReport(args.reportOut, `${JSON.stringify(report, null, 2)}\n`);
  if (args.summaryOut !== undefined) io.appendSummary(args.summaryOut, text);
  return report.met ? 0 : 1;
}

export function realIo(root: string): Io {
  return {
    bench: (file) => {
      const run = spawnSync(process.execPath, ['--max-old-space-size=6000', path.join(root, 'scripts/xlsx-fidelity/bench-open-compiled.mjs'), file, 'worker'], {
        env: { ...process.env, SPINDLE_BENCH_CHECKSUM: '1' },
        stdio: ['ignore', 'pipe', 'inherit'],
        encoding: 'utf8',
        maxBuffer: 1 << 26,
      });
      // (a process that could not start has a null stdout: joined, it is empty)
      return { stdout: [run.stdout].join(''), status: run.status };
    },
    runner: () => ({
      os: `${os.type()} ${os.release()} ${os.arch()}`,
      cpus: os.cpus().length,
      cpuModel: [...new Set(os.cpus().map((c) => c.model))].join(', '),
      memoryMb: Math.round(os.totalmem() / 1024 / 1024),
      node: process.versions.node,
      runId: process.env.GITHUB_RUN_ID,
      image: process.env.ImageVersion,
    }),
    writeReport: (file, text) => writeFileSync(file, text),
    appendSummary: (file, text) => appendFileSync(file, `${text}\n`),
    log: (text) => console.log(text),
  };
}

/* istanbul ignore next -- the entry point: the process exit of `main`, whose every branch the tests drive through `Io` */
if (require.main === module) process.exit(main(process.argv.slice(2), realIo(path.resolve(__dirname, '../..'))));
