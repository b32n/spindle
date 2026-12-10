import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { exportXlsx } from '@b32nio/spindle-io/xlsx';
import type { SpreadsheetDataValidation } from '@b32nio/spindle-shared/export/xlsx';
import { describeHeavy, runChild } from '../../../io/src/xlsx/read/hostile/child';

// Hostile data validations through the editor's model, in child processes with a limited heap and a time limit: tens of thousands of rules, rules with the most ranges a rule may have so that a sheet's ranges are
// millions, a peer's trees that are huge, lists typed in as long as can be, and a shared document with a hundred thousand rule keys. The child opens the file (or reads the room), resolves the rules, edits rows and columns
// and writes the file again.

const PROBE = resolve(__dirname, 'dv-hostile-probe.ts');
const none = (n: number): SpreadsheetDataValidation => ({ ranges: [{ startRow: n, startCol: 0, endRow: n, endCol: 0 }], type: 'none' });

function run(args: string[], bytes?: Uint8Array): ReturnType<typeof runChild<Record<string, unknown>>> {
  const dir = mkdtempSync(join(tmpdir(), 'spindle-hostile-dv-'));
  try {
    if (bytes === undefined) return runChild<Record<string, unknown>>(PROBE, args, { heapMb: 1024, timeoutMs: 240_000 });
    const file = join(dir, 'package.xlsx');
    writeFileSync(file, bytes);
    return runChild<Record<string, unknown>>(PROBE, ['file', file, ...args.slice(1)], { heapMb: 1024, timeoutMs: 240_000 });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}
const sheet = (name: string, dataValidations: SpreadsheetDataValidation[]) => ({ name, cells: new Map(), dataValidations });

describeHeavy('hostile data validations through the model, in child processes', () => {
  it('20,004 rules over four sheets: the first 5,000 of each sheet are rules of the model, the rest are counted, and the file is written again, in a small heap', async () => {
    const rules = Array.from({ length: 5001 }, (_, i) => none(i));
    const bytes = await exportXlsx({ sheets: ['A', 'B', 'C', 'D'].map((n) => sheet(n, rules)) });
    const r = run(['file'], bytes);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ rules: [5000, 5000, 5000, 5000] });
    expect((r.out.resolved as number[]).every((n) => n > 4000)).toBe(true);
    expect(r.out.loss).toContainEqual(['xlsx.package.sizeLimit', 4]);
    expect(r.out.ms as number).toBeLessThan(200_000);
  });

  it('rules with 1,024 ranges each, all the whole sheet: a sheet holds 48 of them (50,000 ranges), the others are counted, and the 49,152 overlapping ranges are resolved, edited and written, in a small heap', async () => {
    const whole = Array.from({ length: 1024 }, () => ({ startRow: 0, startCol: 0, endRow: 1_048_575, endCol: 16_383 }));
    const rules: SpreadsheetDataValidation[] = Array.from({ length: 60 }, () => ({ ranges: whole, type: 'none' as const }));
    const r = run(['file'], await exportXlsx({ sheets: [sheet('S', rules)] }));
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ rules: [48], resolved: [48], ranges: 48 * 1024 });
    expect(r.out.loss).toContainEqual(['xlsx.package.sizeLimit', 12]);
  });

  it('a peer writes 2,000 rules whose trees are 500 levels deep and 50 whose function has 100,000 arguments: every such tree is refused (the rule is read with its text, not enforced), in a small heap', () => {
    const r = run(['peer', 'trees']);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ read: 2051, roomRules: 2051 });
    expect(r.out.ms as number).toBeLessThan(200_000);
  });

  it('a peer writes 5,000 rules of 1,024 ranges each (5 million ranges): a sheet reads 48 of them, up to 50,000 ranges, and the rest are cut by order, in a small heap', () => {
    const r = run(['peer', 'ranges']);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ read: 48, ranges: 48 * 1024, roomRules: 48, resolved: 48 });
  });

  it('a peer writes 5,000 rules with the longest list typed in and 300 with a list of 1,000 items: the first are read, the others are refused, in a small heap', () => {
    const r = run(['peer', 'lists']);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ read: 5000, roomRules: 5000 });
  });

  it('a peer writes 100,000 rule keys, half of them junk: at most the rules of a sheet are read, in a small heap', () => {
    const r = run(['peer', 'junk']);
    expect({ status: r.status, signal: r.signal }).toEqual({ status: 0, signal: null });
    expect(r.out).toMatchObject({ read: 0, roomRules: 0 });
  });

});
