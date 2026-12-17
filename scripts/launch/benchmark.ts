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
  /** The GitHub Actions run whose job measured it: a figure with a run is a CI figure. */
  ciRun?: string;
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
    for (const extra of ['machine', 'ciRun'] as const)
      if (f[extra] !== undefined && (typeof f[extra] !== 'string' || f[extra] === '')) throw new Error(`${BENCHMARK_PATH}: the ${extra} of the figure ${id} must be given in words when it is present`);
  }
  return { machine: raw.machine, provenance: raw.provenance, figures };
}

const fmt = (n: number): string => n.toLocaleString('en-US');
const verdict = (ok: boolean): string => (ok ? 'met' : 'not met');

const NOTE = (r: BenchmarkRecord): string =>
  `recorded from the benchmark commands on a ${r.machine}; rerun to refresh; orders of magnitude only (figures and commands: ${BENCHMARK_PATH})`;

/** L10 is met only when every part is within its bar and every part is a figure of a CI run (the bar is evidenced in CI, not on a development box). */
const ciNote = (figures: Figure[]): string =>
  `measured by the CI job "L10 bench" on a GitHub Actions runner (${[...new Set(figures.map((x) => `run ${x.ciRun}`))].join(', ')}): the median of five runs in fresh processes, the worse of Node 22 and Node 24 for each figure; ${figures[0].machine} (figures, commands and the runs of each Node version: ${BENCHMARK_PATH})`;

export function l10Row(r: BenchmarkRecord): LaunchRow {
  const f = r.figures;
  const parts = [
    { what: 'longest main-thread task', figure: f['l10.longestTaskMs'], limit: L10_TARGETS.longestTaskMs, shown: (n: number) => `${fmt(n)} ms` },
    { what: 'open end to end', figure: f['l10.openMs'], limit: L10_TARGETS.openMs, shown: (n: number) => `${fmt(Math.round(n / 100) / 10)} s` },
    { what: 'peak process RSS', figure: f['l10.peakRssMb'], limit: L10_TARGETS.peakRssMb, shown: (n: number) => `${fmt(n)} MB` },
  ];
  const ok = parts.map((p) => p.figure.value <= p.limit);
  const ci = parts.every((p) => p.figure.ciRun !== undefined && p.figure.machine !== undefined);
  const text = parts.map((p, i) => `${p.what} ${p.shown(p.figure.value)} against ${p.shown(p.limit)}: ${verdict(ok[i])}`).join('; ');
  return {
    id: 'L10',
    area: 'Sheets',
    criterion: '1M-cell / 10 MB import: longest main-thread task, end to end, peak memory',
    target: 'longest task <= 200 ms; <= 5 s; <= 600 MB',
    measured: `${text} (a file of 1,000,000 cells, 5.3 MB; the memory bar is the peak resident size of the measuring process, the figure printed here); ${ci ? ciNote(parts.map((p) => p.figure)) : `${NOTE(r)}; not evidenced in CI`}`,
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
