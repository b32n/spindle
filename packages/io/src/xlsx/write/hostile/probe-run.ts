import { exportXlsx } from '../../writer';
import { build, SHAPES, type Shape } from './shapes';

// What the child process of `../writer-memory.test.ts` does (`probe.ts` calls `probeMain`): builds one shape, exports it, and prints one line of JSON (the
// last line of its output). It is run with a limited heap (`--max-old-space-size`), so running out of memory is the failure; the numbers it reports are
// for a person to read, never asserted (heap and time depend on the machine and on the Node version). The logic is here, and run in this process by
// `probe-run.test.ts`, so that the lines that make the report are measured by jest; `probe.ts` is the thin wrapper that reads `process.argv`.
const VALIDATED = new Set<Shape>(['empty', 'huge-texts', 'links-100k', 'notes-and-threads']);

export interface ProbeResult {
  shape: Shape;
  ms: number;
  bytes: number;
  peakRssMb: number;
  warnings: string[];
  problems?: string[];
  identical?: boolean;
}

/** Builds `shape` (at `scale`), exports it, and measures what the export gave; `twice` exports the same model again and compares the bytes. */
export async function runProbe(shape: string | undefined, twice: boolean, scale?: number): Promise<ProbeResult> {
  if (!SHAPES.includes(shape as Shape)) throw new Error(`unknown shape ${shape}`);
  const input = build(shape as Shape, scale);
  const warnings: string[] = [];
  const t0 = performance.now();
  const bytes = await exportXlsx({ ...input, onWarning: (m) => warnings.push(m) });
  const ms = Math.round(performance.now() - t0);
  // the smaller shapes are also checked by the package validator (its element tree is too much for the millions of cells)
  const problems = VALIDATED.has(shape as Shape) ? (await (await import('../../validate-package')).validateXlsxPackage(bytes)).slice(0, 10) : undefined;
  // a second export of the same model: the same bytes
  const again = twice ? await exportXlsx({ ...input }) : undefined;
  return { shape: shape as Shape, ms, bytes: bytes.length, peakRssMb: Math.round(process.resourceUsage().maxRSS / 1024), warnings, problems, identical: again === undefined ? undefined : Buffer.compare(Buffer.from(bytes), Buffer.from(again)) === 0 };
}

/** The child's whole run: the line of JSON for `argv` (`<shape> [twice]`) on `log`, or the error as a line and status 1 on `exit`. */
export async function probeMain(argv: string[], log: (line: string) => void, exit: (status: number) => void, scale?: number): Promise<void> {
  try {
    log(JSON.stringify(await runProbe(argv[0], argv[1] === 'twice', scale)));
  } catch (e) {
    log(JSON.stringify({ error: String(e), stack: String((e as Error).stack).slice(0, 500) }));
    exit(1);
  }
}
