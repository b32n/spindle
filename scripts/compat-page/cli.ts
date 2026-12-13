/**
 * Generate or check the compatibility page.
 *
 *   npm run compat                       run the three fidelity harnesses (needs `npm run build`) and rewrite documentation/compatibility.md
 *   npm run compat:check                 the same, into memory: exit 1 when the committed page differs
 *   npm run compat -- --xlsx f.json --pptx g.json --docx h.json     use reports a harness already wrote (`--report json --report-out`) instead of running it
 *                                        (CI passes the files of its own fidelity steps; any of the three may be given, the rest are run)
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type { FidelityReport } from '../fidelity-core/report';
import { COMPAT_PAGE_PATH, renderCompatPage } from './render';
import { codeSources } from './sources';

export type FormatKey = 'xlsx' | 'pptx' | 'docx';
const KEYS: FormatKey[] = ['xlsx', 'pptx', 'docx'];
const RUNNERS: Record<FormatKey, string> = {
  xlsx: 'scripts/xlsx-fidelity/cli.ts',
  pptx: 'scripts/pptx-fidelity/cli.ts',
  docx: 'scripts/docx-fidelity/cli.ts',
};

export interface CompatArgs {
  check: boolean;
  reports: Partial<Record<FormatKey, string>>;
}

export interface CompatIo {
  log(line: string): void;
  error(line: string): void;
  readFile(file: string): string;
  writeFile(file: string, text: string): void;
  /** The report of a harness run now, as the `--report json` of its command. */
  runHarness(key: FormatKey): FidelityReport;
}

export function parseCompatArgs(argv: string[]): CompatArgs {
  const args: CompatArgs = { check: false, reports: {} };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    const key = arg.replace(/^--/, '') as FormatKey;
    if (arg === '--check') args.check = true;
    else if (arg.startsWith('--') && KEYS.includes(key)) {
      const file = argv[++i];
      if (!file || file.startsWith('--')) throw new Error(`${arg} needs the path of a JSON report`);
      args.reports[key] = file;
    } else throw new Error(`Unknown argument: ${arg}`);
  }
  return args;
}

/** Run one harness with `--report json` into a fresh temporary file and read the report back. */
export function runHarness(key: FormatKey, root: string): FidelityReport {
  const dir = mkdtempSync(path.join(tmpdir(), 'compat-'));
  try {
    const out = path.join(dir, `${key}.json`);
    const run = spawnSync('npx', ['tsx', RUNNERS[key], '--report', 'json', '--report-out', out], {
      cwd: root,
      encoding: 'utf8',
    });
    if (run.status !== 0)
      throw new Error(
        `The ${key} fidelity run failed (exit ${run.status}); run npm run build first, then its command, to see why:\n${run.stdout}${run.stderr}`
      );
    return JSON.parse(readFileSync(out, 'utf8')) as FidelityReport;
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

export function realIo(root: string): CompatIo {
  return {
    log: (l) => console.log(l),
    error: (l) => console.error(l),
    readFile: (f) => readFileSync(f, 'utf8'),
    writeFile: (f, t) => writeFileSync(f, t),
    runHarness: (key) => runHarness(key, root),
  };
}

/** Returns the process exit code. */
export function main(argv: string[], root: string, io: CompatIo): number {
  let args: CompatArgs;
  try {
    args = parseCompatArgs(argv);
  } catch (e) {
    io.error((e as Error).message);
    return 2;
  }
  let page: string;
  try {
    const report = (key: FormatKey): FidelityReport => {
      const file = args.reports[key];
      return file === undefined
        ? io.runHarness(key)
        : (JSON.parse(io.readFile(file)) as FidelityReport);
    };
    page = renderCompatPage({
      reports: { xlsx: report('xlsx'), pptx: report('pptx'), docx: report('docx') },
      ...codeSources(),
    });
  } catch (e) {
    io.error((e as Error).message);
    return 2;
  }
  const file = path.join(root, COMPAT_PAGE_PATH);
  if (args.check) {
    let committed: string | null = null;
    try {
      committed = io.readFile(file);
    } catch {
      // a missing page is as stale as a changed one
    }
    if (committed === page) {
      io.log(`${COMPAT_PAGE_PATH} is up to date.`);
      return 0;
    }
    io.error(`${COMPAT_PAGE_PATH} is stale; run 'npm run compat' and commit it.`);
    return 1;
  }
  io.writeFile(file, page);
  io.log(`Wrote ${COMPAT_PAGE_PATH}.`);
  return 0;
}

/* istanbul ignore next -- process bootstrap: runs only when the file is executed (tsx), not when Jest imports it */
if (require.main === module) {
  const root = path.resolve(__dirname, '../..');
  process.exit(main(process.argv.slice(2), root, realIo(root)));
}
