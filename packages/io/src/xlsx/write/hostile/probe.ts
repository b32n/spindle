import { exportXlsx } from '../../writer';
import { build, SHAPES, type Shape } from './shapes';

// The child process of `../writer-memory.test.ts`: builds one shape, exports it, and prints one line of JSON (the last line of its output).
// It is run with a limited heap (`--max-old-space-size`), so running out of memory is the failure; the numbers it reports are for a person to read,
// never asserted (heap and time depend on the machine and on the Node version).
const VALIDATED = new Set<Shape>(['empty', 'huge-texts', 'links-100k', 'notes-and-threads']);

(async () => {
  const shape = process.argv[2] as Shape;
  if (!SHAPES.includes(shape)) throw new Error(`unknown shape ${shape}`);
  const input = build(shape);
  const warnings: string[] = [];
  const t0 = performance.now();
  const bytes = await exportXlsx({ ...input, onWarning: (m) => warnings.push(m) });
  const ms = Math.round(performance.now() - t0);
  // the smaller shapes are also checked by the package validator (its element tree is too much for the millions of cells)
  const problems = VALIDATED.has(shape) ? (await import('../../validate-package')).validateXlsxPackage(bytes) : undefined;
  // a second export of the same model: the same bytes
  const again = process.argv[3] === 'twice' ? await exportXlsx({ ...input }) : undefined;
  console.log(JSON.stringify({ shape, ms, bytes: bytes.length, peakRssMb: Math.round(process.resourceUsage().maxRSS / 1024), warnings, problems: problems === undefined ? undefined : (await problems).slice(0, 10), identical: again === undefined ? undefined : Buffer.compare(Buffer.from(bytes), Buffer.from(again)) === 0 }));
})().catch((e) => {
  console.log(JSON.stringify({ error: String(e), stack: String((e as Error).stack).slice(0, 500) }));
  process.exit(1);
});
