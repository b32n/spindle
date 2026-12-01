import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';

// The import rewrite of S8b reads the tokens of every legacy formula with a colon (or a name that can be a range): linear in the formula, with its own stack. 100,000 formulas of eight common
// shapes run in a child process (`hostile/intersection-probe.ts`); the bound is many times the measured figure (a few seconds on a loaded box), it catches a rewrite that became quadratic.

const PROBE = resolve(__dirname, 'hostile/intersection-probe.ts');

describe('the cost of the implicit-intersection rewrite on a workbook of 100,000 formulas, in a child process', () => {
  it('imports and exports 100,000 formulas well within a minute, and the export restores every text', () => {
    const child = spawnSync(process.execPath, ['--max-old-space-size=2000', '--import', 'tsx', PROBE, '100000'], { cwd: resolve(__dirname, '../..'), encoding: 'utf8', timeout: 120_000, maxBuffer: 1024 * 1024 });
    expect({ status: child.status, signal: child.signal, stderr: child.stderr }).toEqual({ status: 0, signal: null, stderr: '' });
    const out = JSON.parse(child.stdout.trim().split('\n').pop() as string) as { importMs: number; exportMs: number; changed: number; restored: number };
    // 4 of the 8 shapes get an `@` (LEN, SUM(..*2), IF, ROUND); the others (SUMPRODUCT, VLOOKUP, cells, SUM and COUNT) are as written
    expect(out.changed).toBe(50_000);
    expect(out.restored).toBe(100_000);
    expect(out.importMs).toBeLessThan(60_000);
    expect(out.exportMs).toBeLessThan(60_000);
  }, 150_000);
});
