/**
 * The two run-time measures of the launch bar that need the importers and the exporter to run (rows L6 and L11), as one command the
 * scoreboard runs in a child process (the importers are asynchronous, the scoreboard is not):
 *
 *   npx tsx scripts/launch/probes.ts --out probes.json     needs `npm run build`; writes `{ safety, roundtrip }`
 *
 * `safety`: the hostile files of `safety.ts` through the built importers of the three formats. `roundtrip`: the number-format codes of the
 * conformance table through the built editor's importer and exporter (`roundtrip.ts`).
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { loadBuiltApi as loadDocx } from '../docx-fidelity/api';
import { loadBuiltApi as loadPptx } from '../pptx-fidelity/api';
import { loadBuiltApi as loadXlsx, type XlsxEditorApi } from '../xlsx-fidelity/api';
import { numberFormatCodes } from './conformance';
import { roundtripCodes, type CodeResult } from './roundtrip';
import { buildZip } from './probe-zip';
import { runSafety, type Importer, type IsolatedRun, type SafetyReport, type SafetyRuntime, type ShippedLimits } from './safety';

export interface Probes {
  safety: SafetyReport;
  roundtrip: CodeResult[];
  /** Set when the probes could not be run to the end (the child timed out or was killed): the reason. Both rows then read 'not measured'. */
  notMeasured?: string;
}

/** The built importers, each reading a package into its model and handing the model back as text. */
export async function builtImporters(): Promise<{ importers: Record<'xlsx' | 'pptx' | 'docx', Importer>; xlsx: XlsxEditorApi }> {
  const [xlsx, docx, pptx] = await Promise.all([loadXlsx(), loadDocx(), loadPptx()]);
  const importPptx = pptx.importPptx;
  return {
    xlsx,
    importers: {
      xlsx: async (bytes) => {
        const workbook = xlsx.createWorkbook();
        await xlsx.importFromXlsx(bytes, workbook);
        return { model: JSON.stringify(workbook.getData()) };
      },
      docx: async (bytes) => {
        const document = docx.createDocument();
        await docx.importFromDocx(bytes, document);
        return { model: JSON.stringify(document.getData()) };
      },
      pptx: async (bytes) => ({ model: JSON.stringify(await (importPptx as NonNullable<typeof importPptx>)(bytes)) }),
    },
  };
}

interface JszipLike {
  support: { nodebuffer: boolean };
  loadAsync(bytes: Uint8Array): Promise<{ files: Record<string, unknown> }>;
}

/** The heap of the process of a reader-budget probe, in MB: the one the memory of the reader is documented at (`DEFAULT_IMPORT_LIMITS`), so a probe is not cut short by a lower default. */
export const ISOLATED_HEAP_MB = 4096;
/** The bound on one such process, in ms: the slowest probe takes a quarter of a minute on an idle machine. */
export const ISOLATED_TIMEOUT_MS = 240_000;

/**
 * Runs a package through the reader in a process of its own (`probe-child.ts`: node, tsx, the built reader) and reads back the line it prints. A process that
 * does not finish in the bound, is killed (out of memory) or prints nothing readable is an end of its own: an error that is not an `ImportError`, which the
 * judge names as a finding. `spawn` is the process runner (injectable for the tests).
 */
export function isolatedRunner(spawn: typeof spawnSync = spawnSync, timeoutMs: number = ISOLATED_TIMEOUT_MS): (bytes: Uint8Array) => Promise<IsolatedRun> {
  const root = path.resolve(__dirname, '../..');
  return async (bytes) => {
    const dir = mkdtempSync(path.join(tmpdir(), 'probe-child-'));
    try {
      const file = path.join(dir, 'package.zip');
      writeFileSync(file, bytes);
      const run = spawn(process.execPath, [`--max-old-space-size=${ISOLATED_HEAP_MB}`, '--import', 'tsx', 'scripts/launch/probe-child.ts', file], { cwd: root, encoding: 'utf8', maxBuffer: 16 * 1024 * 1024, timeout: timeoutMs, killSignal: 'SIGKILL' });
      const lines = (run.stdout ?? '').trim().split('\n');
      try {
        if (run.status === 0) return JSON.parse(lines[lines.length - 1]) as IsolatedRun;
      } catch {
        // an unreadable line is the same end as a process that did not finish
      }
      const lastError = (run.stderr ?? '').trim().split('\n').pop() as string;
      const why = run.error?.message ?? (run.signal === null ? `exit status ${String(run.status)}${lastError === '' ? '' : `: ${lastError}`}` : `killed by ${run.signal}`);
      return { value: { threw: { name: 'Error', code: undefined, message: `the probe process did not give an end (${why}; bound ${timeoutMs / 1000} s)` } }, elapsedMs: 0, growthBytes: 0 };
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  };
}

/**
 * What the safety run is given: the limits the built importers ship, and the switch of the zip library's UTF-8 decoder. The library is
 * the one this script loads (the importers load the same module: there is one copy in the tree), and each switch proves it took, so a
 * second copy cannot be switched instead: a name in an overlong form must list as the letter it spells (a Buffer would make U+FFFD of it).
 */
export async function builtRuntime(): Promise<SafetyRuntime> {
  const limits = ((await import('@b32nio/spindle-io/xlsx')) as unknown as { DEFAULT_IMPORT_LIMITS: ShippedLimits }).DEFAULT_IMPORT_LIMITS;
  const jszip = require('jszip') as JszipLike;
  const listing = async (): Promise<string[]> => Object.keys((await jszip.loadAsync(buildZip([{ name: 'label', nameBytes: [0xc1, 0x81], data: 'x' }]))).files);
  const withDecoder: SafetyRuntime['withDecoder'] = async (browser, run) => {
    const before = jszip.support.nodebuffer;
    jszip.support.nodebuffer = !browser;
    try {
      const names = await listing();
      if (browser !== (names[0] === 'A')) throw new Error(`the zip library's decoder did not switch (an overlong A listed as ${JSON.stringify(names[0])})`);
      return await run();
    } finally {
      jszip.support.nodebuffer = before;
    }
  };
  return { limits, withDecoder, isolated: isolatedRunner() };
}

export async function collectProbes(): Promise<Probes> {
  const { importers, xlsx } = await builtImporters();
  return { safety: await runSafety(importers, undefined, undefined, undefined, await builtRuntime()), roundtrip: await roundtripCodes(xlsx, numberFormatCodes()) };
}

/** Returns the exit code; the report goes to the file after `--out`. */
export async function main(argv: string[], collect: () => Promise<Probes>): Promise<number> {
  const at = argv.indexOf('--out');
  if (at < 0 || argv[at + 1] === undefined) {
    console.error('usage: probes.ts --out <file.json>');
    return 2;
  }
  writeFileSync(argv[at + 1], JSON.stringify(await collect()));
  return 0;
}

/* istanbul ignore next -- process bootstrap: runs only when the file is executed (tsx), not when Jest imports it */
if (require.main === module) {
  main(process.argv.slice(2), collectProbes).then(
    (code) => process.exit(code),
    (e: unknown) => {
      console.error(e instanceof Error ? e.message : String(e));
      process.exit(1);
    }
  );
}
