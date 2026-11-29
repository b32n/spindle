import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';

// ---------------------------------------------------------------------------
// What formats in a file can cost the editor on load and on save: a million styled cells over more formats than the pool holds, and a
// thousand sheets with 16,384 column ranges each. Each runs in a child process (`hostile/style-probe.ts`) under a heap limit and a time
// limit, so "bounded" is a fact the process proves by finishing, not a reading of this process's clock or heap (which differ between
// Node versions). What is asserted is what the import gave.
// ---------------------------------------------------------------------------

const PROBE = resolve(__dirname, 'hostile/style-probe.ts');

interface Out {
  error?: string;
  zipBytes?: number;
  sheets?: number;
  cells?: number;
  styles?: number;
  colFormatSheets?: number;
  warnings?: number;
  loss?: Array<[string, string, number]>;
}

function run(shape: string, heapMb: number, timeoutMs: number): { out: Out; status: number | null; signal: string | null; stderr: string } {
  const child = spawnSync(process.execPath, [`--max-old-space-size=${heapMb}`, '--import', 'tsx', PROBE, shape], { cwd: resolve(__dirname, '../..'), encoding: 'utf8', timeout: timeoutMs, maxBuffer: 1024 * 1024 });
  const line = (child.stdout ?? '').trim().split('\n').pop() as string;
  let out: Out = {};
  try {
    if (line.startsWith('{')) out = JSON.parse(line) as Out;
  } catch {
    // killed in the middle of the line: the status and signal say why
  }
  return { out, status: child.status, signal: child.signal, stderr: [child.error?.message ?? '', child.stderr ?? ''].join(' ').trim().slice(0, 2_000) };
}

describe('importing and exporting formats of a hostile shape, in a child process with a heap and a time limit', () => {
  it('a million cells over 70,000 distinct formats: every cell is kept, the style list stops at its limit and says so', () => {
    const { out, status, signal, stderr } = run('cells1m', 2048, 400_000);
    expect({ status, signal, stderr }).toEqual({ status: 0, signal: null, stderr: '' });
    expect(out.error).toBeUndefined();
    expect(out.cells).toBe(1_000_000);
    expect(out.styles).toBeLessThanOrEqual(65_536);
    expect(out.loss).toContainEqual(['xlsx.package.sizeLimit', 'cell format(s) past the style limit', expect.any(Number)]);
  }, 500_000);

  it('250 sheets with 16,384 full-width <col> elements each (the reader test in io has 1,000): the column budget holds, the sheets that fit keep their column format', () => {
    const { out, status, signal, stderr } = run('cols1000', 2048, 400_000);
    expect({ status, signal, stderr }).toEqual({ status: 0, signal: null, stderr: '' });
    expect(out.error).toBeUndefined();
    expect(out.sheets).toBe(250);
    expect(out.colFormatSheets).toBeGreaterThan(0);
    expect(out.colFormatSheets).toBeLessThan(250);
    expect(out.warnings).toBeLessThan(100);
    // a whole-sheet column format is one format over many columns: it is no "format past the sheet"
    expect((out.loss ?? []).filter(([, label]) => label.includes('past the sheet'))).toEqual([]);
  }, 500_000);
});
