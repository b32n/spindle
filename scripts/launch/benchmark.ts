/**
 * The two timing rows of the launch bar, L10 and L17, from `scripts/launch/benchmark-record.json`.
 *
 * The scoreboard times nothing: a timing is a figure of one machine on one day. The record is written by hand from the benchmark commands
 * (each figure carries its command, how it was summarised, and the machine class in words) and is refreshed by rerunning them. This
 * file reads it, refuses a record with a figure missing, and judges each figure against the target of the bar: a row is met only when
 * every part of it is. A figure is never invented here; the L17 budget is the one the benchmark script itself applies (`budgetFor`).
 */
import { budgetFor } from '../review-pack/helpers';
import type { LaunchRow } from './scoreboard';

export const BENCHMARK_PATH = 'scripts/launch/benchmark-record.json';

export interface Figure {
  value: number;
  unit: string;
  /** How the figure was taken from the runs (median of five, largest of three). */
  statistic: string;
  /** The command that produces it. */
  command: string;
  /** The machine of this figure when it is not the record's (the L10 figures are of a CI runner). */
  machine?: string;
  /** The medians of the CI runs it is taken from, one entry per run and Node version: a figure with runs is a CI figure, and its value is the worst of the medians. */
  ciRuns?: CiMedian[];
}

/** The median and range of five runs of the job "L10 bench" for one Node version in one GitHub Actions run. */
export interface CiMedian {
  /** The id of the GitHub Actions run (digits). */
  run: string;
  node: string;
  median: number;
  min: number;
  max: number;
}

export interface BenchmarkRecord {
  machine: string;
  provenance: string;
  figures: Record<string, Figure>;
}

/** The target of the bar for row L10 (plan section 7.3): the longest main-thread task, the open end to end, the peak memory. */
export const L10_TARGETS = { longestTaskMs: 200, openMs: 5000, peakRssMb: 600 } as const;

export const DECKS = [100, 200] as const;

export const REQUIRED_FIGURES: readonly string[] = [
  'l10.longestTaskMs',
  'l10.openMs',
  'l10.peakRssMb',
  ...DECKS.flatMap((n) => [`l17.${n}.importMs`, `l17.${n}.filmstripMs`, `l17.${n}.rssMiB`]),
];

const runsOf = (f: Figure): CiMedian[] => f.ciRuns ?? [];

const positive = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v) && v > 0;

/** A figure of CI runs: a list that is not empty, each entry a run id of digits with its median inside its range, and the figure the worst (largest) of the medians. */
function checkCiRuns(id: string, value: number, runs: unknown): void {
  if (!Array.isArray(runs) || runs.length === 0) throw new Error(`${BENCHMARK_PATH}: the ciRuns of the figure ${id} must be a list of at least one run`);
  for (const entry of runs as Array<Partial<CiMedian> | null>) {
    if (entry === null || typeof entry !== 'object' || typeof entry.run !== 'string' || !/^\d+$/.test(entry.run))
      throw new Error(`${BENCHMARK_PATH}: the run of an entry of ciRuns of the figure ${id} must be made of digits`);
    if (typeof entry.node !== 'string' || entry.node === '') throw new Error(`${BENCHMARK_PATH}: the Node version of run ${entry.run} of the figure ${id} must be given`);
    if (!positive(entry.median) || !positive(entry.min) || !positive(entry.max) || entry.min > entry.median || entry.median > entry.max)
      throw new Error(`${BENCHMARK_PATH}: the median and range of run ${entry.run} (Node ${entry.node}) of the figure ${id} must be positive numbers with min <= median <= max`);
  }
  const worst = Math.max(...(runs as CiMedian[]).map((x) => x.median));
  if (value !== worst) throw new Error(`${BENCHMARK_PATH}: the figure ${id} is ${value}, not the worst median of its runs (${worst})`);
}

const L10_CI_FIGURES = ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb'] as const;

/** The Node versions the job runs on: each figure of CI runs has a job of each, in every run it cites. */
const CI_NODES = ['22', '24'] as const;

const pairsOf = (f: Figure): string[] => runsOf(f).map((x) => `${x.run}/${x.node}`).sort();

/**
 * The runs of the three L10 figures as a set: no (run, Node) pair twice in a figure, a job of Node 22 and of Node 24 in each, the same pairs
 * in the three figures (a figure cannot cite a run the others do not), and each Node version named in a figure's machine text with a version of
 * that major (`22.24.0` for "22"); the text is only searched for a version, not tied to a run, because the runs differ in the patch version.
 */
export function checkCiSet(figures: Record<string, Figure>): void {
  let first: string | undefined;
  for (const id of L10_CI_FIGURES) {
    const f = figures[id];
    const pairs = pairsOf(f);
    const twice = pairs.find((p, i) => pairs.indexOf(p) !== i);
    if (twice !== undefined) throw new Error(`${BENCHMARK_PATH}: the ciRuns of the figure ${id} list the job ${twice} (run/Node) twice`);
    for (const node of CI_NODES)
      if (!runsOf(f).some((x) => x.node === node)) throw new Error(`${BENCHMARK_PATH}: the ciRuns of the figure ${id} have no job of Node ${node}`);
    if (typeof f.machine !== 'string') throw new Error(`${BENCHMARK_PATH}: the figure ${id} has ciRuns and must name its machine`);
    for (const x of runsOf(f))
      if (!new RegExp(`(?<![\\d.])${x.node}\\.\\d+\\.\\d+(?![\\d.])`).test(f.machine))
        throw new Error(`${BENCHMARK_PATH}: the machine of the figure ${id} names no Node ${x.node} version, but run ${x.run} has a job of Node ${x.node}`);
    if (first === undefined) first = id;
    else if (pairs.join() !== pairsOf(figures[first]).join()) throw new Error(`${BENCHMARK_PATH}: the ciRuns of the figure ${id} are not the runs and Node versions of the figure ${first}`);
  }
}

/** The record in `text`; an error that names what is wrong when the JSON is not a record, or a figure is missing or is not a positive number. */
export function parseBenchmarkRecord(text: string): BenchmarkRecord {
  const raw = JSON.parse(text) as Partial<BenchmarkRecord>;
  if (typeof raw.machine !== 'string' || raw.machine === '' || typeof raw.provenance !== 'string' || raw.provenance === '')
    throw new Error(`${BENCHMARK_PATH}: the machine class and the provenance must be given in words`);
  const figures = raw.figures ?? {};
  for (const id of REQUIRED_FIGURES) {
    const f = figures[id] as Partial<Figure> | undefined;
    if (f === undefined) throw new Error(`${BENCHMARK_PATH}: the figure ${id} is missing`);
    if (typeof f.value !== 'number' || !Number.isFinite(f.value) || f.value <= 0)
      throw new Error(`${BENCHMARK_PATH}: the figure ${id} is not a positive number`);
    if (!f.unit || !f.statistic || !f.command) throw new Error(`${BENCHMARK_PATH}: the figure ${id} needs its unit, statistic and command`);
    if (f.machine !== undefined && (typeof f.machine !== 'string' || f.machine === ''))
      throw new Error(`${BENCHMARK_PATH}: the machine of the figure ${id} must be given in words when it is present`);
    if (f.ciRuns !== undefined) checkCiRuns(id, f.value, f.ciRuns);
  }
  checkCiSet(figures);
  return { machine: raw.machine, provenance: raw.provenance, figures };
}

const fmt = (n: number): string => n.toLocaleString('en-US');
const verdict = (ok: boolean): string => (ok ? 'met' : 'not met');

const NOTE = (r: BenchmarkRecord): string =>
  `recorded from the benchmark commands on a ${r.machine}; rerun to refresh; orders of magnitude only (figures and commands: ${BENCHMARK_PATH})`;


/** Two CI runs on one box differ by tens of percent: the row states the worst median (the figure) and the spread behind it. */
const spread = (f: Figure, shown: (n: number) => string): string => {
  const runs = runsOf(f);
  const medians = runs.map((x) => x.median);
  return `medians ${shown(Math.min(...medians))} to ${shown(Math.max(...medians))} across ${runs.length} jobs, worst single run ${shown(Math.max(...runs.map((x) => x.max)))}`;
};

/** The run ids of the CI figures in the order they first appear, as a list in words (`a, b and c`). */
export const runIds = (figures: Figure[]): string[] => [...new Set(figures.flatMap((x) => runsOf(x).map((c) => c.run)))];
export const inWords = (items: string[]): string => (items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`);

/** The medians of a figure's jobs as the record's statistic words them, so that the text can be compared with the entries and never copied by hand. */
export const describeCiRuns = (f: Figure): string =>
  runsOf(f).map((x) => `run ${x.run} Node ${x.node}: ${fmt(x.median)} (range ${fmt(x.min)} to ${fmt(x.max)})`).join('; ');

/** The worst single run of a figure over all its jobs. */
export const worstSingle = (f: Figure): number => Math.max(...runsOf(f).map((x) => x.max));

/** Whether the runs of the three figures are a set `checkCiSet` accepts (a record that is not goes on as a record of no CI run: not met). */
const ciSetOk = (figures: Record<string, Figure>): boolean => {
  try {
    checkCiSet(figures);
    return true;
  } catch {
    return false;
  }
};

/** L10 is met only when every part is within its bar and every part is a figure of CI runs (the bar is evidenced in CI, not on a development box). */
const ciNote = (figures: Figure[]): string => {
  const ids = runIds(figures);
  return `measured by the CI job "L10 bench" on a GitHub Actions runner (runs ${inWords(ids)}): each figure is the worst median of five runs in fresh processes across those runs and both Node 22 and Node 24, not the best, and the worst of the cited runs, not of every run: runs of later commits are not in the record and are read from the job; ${figures[0].machine}. A snapshot of the cited runs, not a live status: the job runs again on every push and pull request and shows red when a median misses a bar, it is not a required check on pull requests, and the artifacts of the cited runs are kept 90 days; release rule: 0.6.0 cannot be released unless the job is green on the release commit on master, on Node 22 and on Node 24, and the record is refreshed from that run if the code under test changed (figures, commands and the median of each job: ${BENCHMARK_PATH})`;
};

export function l10Row(r: BenchmarkRecord): LaunchRow {
  const f = r.figures;
  const mb = (n: number): string => `${fmt(n)} MB`;
  const parts = [
    { what: 'longest main-thread task', figure: f['l10.longestTaskMs'], limit: L10_TARGETS.longestTaskMs, shown: (n: number) => `${fmt(n)} ms` },
    { what: 'open end to end', figure: f['l10.openMs'], limit: L10_TARGETS.openMs, shown: (n: number) => `${fmt(Math.round(n / 100) / 10)} s` },
    { what: 'peak process RSS', figure: f['l10.peakRssMb'], limit: L10_TARGETS.peakRssMb, shown: mb },
  ];
  const ok = parts.map((p) => p.figure.value <= p.limit);
  const ci = parts.every((p) => p.figure.ciRuns !== undefined && p.figure.machine !== undefined) && ciSetOk(f);
  const text = parts
    .map((p, i) => `${p.what} ${p.shown(p.figure.value)} against ${p.shown(p.limit)}: ${verdict(ok[i])}${ci ? ` (worst median; ${spread(p.figure, p.shown)})` : ''}`)
    .join('; ');
  const worstRss = worstSingle(f['l10.peakRssMb']);
  const strictMiB = (L10_TARGETS.peakRssMb * 1e6) / 1048576;
  const strict = worstRss <= strictMiB ? `${fmt(Math.floor(strictMiB - worstRss))} MiB under` : 'over';
  const unit = ci ? `; the peak is KiB/1024 (MiB) compared with the bar's 600 as it is, and the worst single run of ${fmt(worstRss)} MiB is about ${fmt(Math.round(worstRss * 1.048576))} MB decimal, ${fmt(L10_TARGETS.peakRssMb - worstRss)} MiB under the bar (${strict} the bar read as 600 decimal MB, ${fmt(Math.floor(strictMiB))} MiB): the memory margin is the thin one` : '';
  return {
    id: 'L10',
    area: 'Sheets',
    criterion: '1M-cell / 10 MB import: longest main-thread task, end to end, peak memory',
    target: 'longest task <= 200 ms; <= 5 s; <= 600 MB',
    measured: `${text} (a file of 1,000,000 cells, 5.3 MB; the memory bar is the peak resident size of the measuring process, the figure printed here${unit}); ${ci ? ciNote(parts.map((p) => p.figure)) : `${NOTE(r)}; not evidenced in CI`}`,
    status: ok.every(Boolean) && ci ? 'met' : 'not met',
  };
}

export function l17Row(r: BenchmarkRecord): LaunchRow {
  const f = r.figures;
  const decks = DECKS.map((n) => {
    const budget = budgetFor(n);
    const checks = [
      { v: f[`l17.${n}.importMs`].value, limit: budget.importMs, unit: 'ms', what: 'import' },
      { v: f[`l17.${n}.filmstripMs`].value, limit: budget.filmstripMs, unit: 'ms', what: 'filmstrip' },
      { v: f[`l17.${n}.rssMiB`].value, limit: budget.rssMiB, unit: 'MiB', what: 'memory' },
    ];
    return {
      ok: checks.every((c) => c.v <= c.limit),
      text: `${n} slides: ${checks.map((c) => `${c.what} ${fmt(c.v)} ${c.unit} (budget ${fmt(c.limit)})`).join(', ')}`,
    };
  });
  return {
    id: 'L17',
    area: 'Slides',
    criterion: '100-slide deck import and filmstrip render; 200-slide benchmark recorded',
    target: 'recorded; budget set in K17',
    measured: `${decks.map((d) => d.text).join('; ')}; ${decks.every((d) => d.ok) ? 'within' : 'over'} the K17 budget; ${NOTE(r)}`,
    status: decks.every((d) => d.ok) ? 'met' : 'not met',
  };
}
