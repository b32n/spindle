/**
 * The compatibility page (documentation/compatibility.md), rendered from data. Nothing here reads a file or runs a harness:
 * `renderCompatPage` takes the three harness reports (`--report json`) and what `sources.ts` reads from the code, and returns
 * the markdown. The output is sorted and carries no date, run id or path, so the same input is the same page.
 */
import type { FidelityReport, ReportFile } from '../fidelity-core/report';

export type LossState = 'kept' | 'approximated' | 'lost';

export interface AppFormats {
  app: string;
  /** Extensions the Open button takes, as the `accept` attribute (`.xlsx,.csv,.tsv`). */
  open: string;
  /** What the Download menu writes: `Microsoft Excel (.xlsx)`. */
  download: string[];
}

export interface CompatInput {
  reports: { xlsx: FidelityReport; pptx: FidelityReport; docx: FidelityReport };
  formats: AppFormats[];
  csv: { delimiters: string[]; encodings: string[]; notRead: string[] };
  limits: Record<string, number>;
  functions: Array<{ name: string; category: string }>;
}

const FORMATS = [
  { key: 'xlsx', heading: 'Excel (.xlsx)' },
  { key: 'pptx', heading: 'PowerPoint (.pptx)' },
  { key: 'docx', heading: 'Word (.docx)' },
] as const;

export const COMPAT_PAGE_PATH = 'documentation/compatibility.md';

/** The state a loss item reports: the harness keeps only the effect text, which starts with it (an item with no state is lost). */
export function stateOf(effect: string): LossState {
  const m = /^(kept|approximated|lost)\b/.exec(effect);
  return m ? (m[1] as LossState) : 'lost';
}

/** The first sentence of an effect, without its state word: up to the first full stop outside brackets, at most 240 characters. */
export function shortEffect(effect: string): string {
  const body = effect.replace(/^(kept|approximated|lost)\b:?\s*/, '');
  let depth = 0;
  let end = body.length;
  for (let i = 0; i < body.length; i++) {
    const c = body[i];
    if (c === '(') depth++;
    else if (c === ')') depth = Math.max(0, depth - 1);
    else if (c === '.' && depth === 0 && (i + 1 === body.length || body[i + 1] === ' ')) {
      end = i;
      break;
    }
  }
  const sentence = body.slice(0, end);
  return sentence.length > 240 ? `${sentence.slice(0, 239).trimEnd()}…` : sentence;
}

const cell = (text: string): string => text.replace(/\|/g, '\\|').replace(/\s+/g, ' ').trim();
const num = (n: number): string => n.toLocaleString('en-US');
const table = (head: string[], rows: string[][]): string[] => [
  `| ${head.join(' | ')} |`,
  `|${head.map(() => '---').join('|')}|`,
  ...rows.map((r) => `| ${r.map(cell).join(' | ')} |`),
  '',
];
const compare = (a: string, b: string): number => (a < b ? -1 : a > b ? 1 : 0);

interface FeatureRow {
  id: string;
  states: Set<LossState>;
  files: number;
  objects: number;
  effects: Map<LossState, string>;
}

/** One row per loss id: the files it appears in, the objects counted, its states, and the first clause of the first file's effect per state. */
export function featureRows(files: ReportFile[]): FeatureRow[] {
  const rows = new Map<string, FeatureRow>();
  for (const file of [...files].sort((a, b) => compare(a.id, b.id))) {
    for (const item of file.loss) {
      let row = rows.get(item.id);
      if (!row)
        rows.set(
          item.id,
          (row = { id: item.id, states: new Set(), files: 0, objects: 0, effects: new Map() })
        );
      const state = stateOf(item.effect);
      row.states.add(state);
      row.files++;
      row.objects += item.count;
      if (!row.effects.has(state)) row.effects.set(state, shortEffect(item.effect));
    }
  }
  return [...rows.values()].sort((a, b) => compare(a.id, b.id));
}

const STATE_ORDER: LossState[] = ['kept', 'approximated', 'lost'];

function corpusRows(report: FidelityReport): string[][] {
  const files = report.files;
  const refused = files.filter((f) => f.importError !== null);
  const roundTripped = files.filter((f) => f.roundtrip.status !== 'skipped-import-error');
  const clean = roundTripped.filter(
    (f) => f.roundtrip.status === 'ok' && (f.roundtrip.diff?.total ?? 0) === 0
  );
  const rows: string[][] = [
    ['Files in the corpus', num(files.length)],
    [
      'Files refused with a named message',
      `${num(refused.length)} (${num(refused.filter((f) => f.importExpectation === 'as-expected').length)} as the manifest expects)`,
    ],
    ['Files imported', num(files.length - refused.length)],
    ['Files saved and read again', num(roundTripped.length)],
    ['…of them with no difference after the round trip', num(clean.length)],
    [
      'Differences after the round trip, in all files',
      num(roundTripped.reduce((n, f) => n + (f.roundtrip.diff?.total ?? 0), 0)),
    ],
    [
      'Files with a problem the harness flags',
      num(files.filter((f) => f.problems.length > 0).length),
    ],
    ['Loss items recorded, in all files', num(files.reduce((n, f) => n + f.loss.length, 0))],
  ];
  const ledgers = files.flatMap((f) => (f.ledger ? [f.ledger] : []));
  if (ledgers.length > 0) {
    const sum = (k: 'total' | 'mapped' | 'opaque' | 'dropped' | 'refused' | 'unaccounted'): number =>
      ledgers.reduce((n, l) => n + l[k], 0);
    rows.push(
      ['Package parts in the corpus', num(sum('total'))],
      ['…mapped to the model', num(sum('mapped'))],
      ['…kept as written (opaque)', num(sum('opaque'))],
      ['…dropped on purpose', num(sum('dropped'))],
      ['…refused with the package, by design', num(sum('refused'))],
      ['…accounted for by nothing', num(sum('unaccounted'))]
    );
  }
  const values = files.flatMap((f) => (f.values ? [f.values] : []));
  if (values.length > 0) {
    const sum = (k: 'compared' | 'matched' | 'mismatched' | 'cachedOnly'): number =>
      values.reduce((n, v) => n + (v[k] ?? 0), 0);
    rows.push(
      ['Formula results compared with the values saved in the files', num(sum('compared'))],
      ['…equal', num(sum('matched'))],
      ['…different', num(sum('mismatched'))],
      ['Formulas the engine cannot evaluate (they keep the saved value)', num(sum('cachedOnly'))]
    );
  }
  return rows;
}

function formatSection(heading: string, report: FidelityReport): string[] {
  const out = [`### ${heading}`, '', ...table(['Measure', 'Value'], corpusRows(report))];
  if (report.scoreboard.length > 0) {
    out.push(
      'Launch-bar rows the harness measures for this format:',
      '',
      ...table(
        ['Row', 'Criterion', 'Target', 'Measured', 'Status'],
        [...report.scoreboard]
          .sort((a, b) => compare(a.id, b.id))
          .map((r) => [r.id, r.criterion, r.target, r.measured, r.status])
      )
    );
  }
  return out;
}

function featureSection(heading: string, report: FidelityReport): string[] {
  const rows = featureRows(report.files);
  const tally = STATE_ORDER.map(
    (s) => `${num(rows.filter((r) => r.states.has(s)).length)} ${s}`
  ).join(', ');
  return [
    `### ${heading}`,
    '',
    `${num(rows.length)} features appear in the corpus (${tally}; a feature in two states counts in both).`,
    '',
    ...table(
      ['Feature', 'State', 'Files', 'Objects', 'What happens'],
      rows.map((r) => {
        const states = STATE_ORDER.filter((s) => r.states.has(s));
        return [
          `\`${r.id}\``,
          states.join(', '),
          num(r.files),
          num(r.objects),
          states
            .map((s) => (states.length > 1 ? `${s}: ` : '') + (r.effects.get(s) as string))
            .join('; '),
        ];
      })
    ),
  ];
}

function functionSection(functions: CompatInput['functions']): string[] {
  const byCategory = new Map<string, string[]>();
  for (const f of functions)
    byCategory.set(f.category, [...(byCategory.get(f.category) ?? []), f.name]);
  const out = [
    `The formula engine registers **${num(functions.length)} functions**. This is the whole list, by category; the evidence for each one is in [Function list](sheets/core/functions.md). A function that is not listed is not supported: the cell keeps the result saved in the file (see \`xlsx.formulas.unsupported\` above) and shows \`#NAME?\` when it is typed in.`,
    '',
  ];
  for (const category of [...byCategory.keys()].sort(compare)) {
    const names = (byCategory.get(category) as string[]).sort(compare);
    out.push(`**${category} (${num(names.length)}):** ${names.join(', ')}`, '');
  }
  return out;
}

export function renderCompatPage(input: CompatInput): string {
  const { reports } = input;
  const out: string[] = [
    '# Compatibility',
    '',
    '<!-- Generated by `npm run compat` (scripts/compat-page) from the fidelity harness reports and the code. Do not edit by hand: `npm run compat:check` fails when this page is stale. -->',
    '',
    'Compatibility is measured in the open. This page is generated from the output of the three fidelity harnesses (one per format), each run over a corpus of files committed in `fixtures/`, and from the code itself: every figure below comes from there, none is typed by hand. Files we have not tested may differ. The corpus is made of files written for this repository (the manifest of each corpus names the tool that made each file), so these figures say how Spindle treats those files, not how it treats every file in the world.',
    '',
    'What Spindle does with a feature it does not edit is one of three things, the **state** in the tables below: **kept** (stored unchanged and written back when you save; not editable, and shown or shown as a placeholder), **approximated** (kept, but drawn or edited in a simpler form) or **lost** (not in the file you save). Before an import, the dialog lists the same items for your file. Macros are never run or kept. External links are never fetched. Encrypted files and legacy binary files (`.xls`, `.ppt`, `.doc`) are not supported: they are refused with a message that says why.',
    '',
    '## What opens and what is written',
    '',
    ...table(
      ['Editor', 'Open takes', 'Download writes'],
      [...input.formats]
        .sort((a, b) => compare(a.app, b.app))
        .map((f) => [f.app, f.open.split(',').join(', '), f.download.join('; ')])
    ),
    `Text files: the delimiter is one of ${input.csv.delimiters.join(', ')}. Encodings read: ${input.csv.encodings.join('; ')}. Not read: ${input.csv.notRead.join('; ')}. See [import-loss](import-loss.md#csv-and-tsv-s21).`,
    '',
    '## The corpus, per format',
    '',
    ...FORMATS.flatMap((f) => formatSection(f.heading, reports[f.key])),
    '## Features in the corpus, and what happens to them',
    '',
    'One row per feature id (the ids are the ones the import dialog and `ImportLossReport` use; [import-loss](import-loss.md) says what each id counts). *Files* is the number of corpus files that have the feature, *Objects* the number counted in all of them. These are the known limits: a feature that is not in this table is either handled in full or not in the corpus.',
    '',
    ...FORMATS.flatMap((f) => featureSection(f.heading, reports[f.key])),
    '## Limits on what can be opened',
    '',
    'The defaults of the importers (`DEFAULT_IMPORT_LIMITS`); a host can change them, and a file over a limit is refused or cut with a loss item that says which limit.',
    '',
    ...table(
      ['Limit', 'Default'],
      Object.keys(input.limits)
        .sort(compare)
        .map((k) => [`\`${k}\``, num(input.limits[k])])
    ),
    '## Functions',
    '',
    ...functionSection(input.functions),
  ];
  return `${out.join('\n').trimEnd()}\n`;
}
