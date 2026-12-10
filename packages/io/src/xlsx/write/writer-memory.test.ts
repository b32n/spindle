import { resolve } from 'node:path';
import { describeHeavy, MB, runChild } from '../read/hostile/child';
import type { ProbeResult } from './hostile/probe-run';
import { SHAPES, type Shape } from './hostile/shapes';

// ---------------------------------------------------------------------------
// The writer's memory and time are facts a process proves by surviving (see `read/hostile/child.ts`): each of the biggest models the app can
// hold, or that a hostile document or peer can make it hold, is built and exported by `hostile/probe.ts` in a child process whose heap is
// limited (`--max-old-space-size`) and whose time is limited. Running out of memory or time is the failure; nothing is read off this
// test process's heap or clock (they depend on the Node version and on the load of the machine: CI runs two Node versions). What is asserted
// is what the export gave: the warnings (every cut is told), the size of the file, the validator's verdict where the shape is small enough to
// validate, and that a second export of the same model gives the same bytes. The numbers measured are in the PR body, not here.
// ---------------------------------------------------------------------------

const PROBE = resolve(__dirname, 'hostile/probe.ts');

type Result = ProbeResult & { error?: string };

describeHeavy('the package writer on the biggest models: memory and time stay bounded', () => {
  // [shape, heap MB, time limit in seconds (8 to 20 times what a laptop takes), largest file in MB, what the warnings say]
  const shapes: Array<[Shape, number, number, number, (w: string[]) => void]> = [
    ['empty', 256, 60, 0.01, (w) => expect(w).toEqual([])],
    ['cells-1m', 1024, 120, 12, (w) => expect(w).toEqual([])],
    ['strings-distinct-1m', 1024, 120, 12, (w) => expect(w).toEqual([])],
    ['full-width', 1024, 120, 20, (w) => expect(w).toEqual([])],
    ['sheets-20k', 1024, 180, 20, (w) => expect(w).toEqual([])],
    ['merges-300k', 1024, 120, 12, (w) => expect(w).toEqual([])],
    // 200,000 cells with 100,000 looks: the 64,000 cell formats of the format are the limit, and the cells past it have the default look
    ['styles-100k', 1024, 120, 6, (w) => expect(w).toEqual([expect.stringMatching(/^\d+ cell format\(s\) were not written: a workbook holds at most 64000/)])],
    // 65,530 links of 100,000 are written
    ['links-100k', 768, 60, 6, (w) => expect(w).toEqual(['34470 hyperlink(s) were not written: an address other than http, https, mailto or tel, a location that is not valid, or more than 65530 on a sheet.'])],
    // 110,000 notes (100,000 are written) and 35,000 threads (none: the notes used the file's limit up), 5,000 of them past the limit of threaded comments
    ['notes-and-threads', 1024, 120, 8, (w) => expect(w.join('\n')).toMatch(/45000 note\(s\) were left out of the file \(at most 100000 are written\)/)],
    // conditional formats (S17): a million rules (100,000 are written), two million ranges (a million are), 3,000 kept rules of 15,000 characters (8 Mi are), 100,000 formats (64,000 are), 100,000 links to twins in a list of as many GUIDs (all)
    ['cf-rules-1m', 1024, 120, 12, (w) => {
      expect(w).toHaveLength(21);
      expect(w[20]).toBe('xlsx.cf.dropped: 899980 more conditional format item(s) were left out (the first 20 are named above).');
      expect(w[0]).toMatch(/^xlsx\.cf\.dropped: sheet "Rules": block 1: rule 100001 \(duplicateValues\) is past the 100000 rules a file written here holds/);
    }],
    ['cf-ranges-2m', 1024, 120, 20, (w) => {
      expect(w.every((m) => m.startsWith('xlsx.cf.dropped: '))).toBe(true);
      expect(w[0]).toMatch(/block 977: its ranges are past the 1000000 a file written here holds/);
    }],
    ['cf-raw-3000', 1024, 120, 12, (w) => {
      expect(w).toHaveLength(21);
      expect(w[0]).toMatch(/^xlsx\.cf\.dropped: sheet "Raw": block 1: rule \d+ \(opaque\): the original text of the rules is past the 8388608 characters/);
    }],
    ['cf-dxfs-100k', 1024, 120, 12, (w) => {
      expect(w).toHaveLength(21);
      expect(w[0]).toMatch(/rule 64001 \(duplicateValues\): the workbook already has 64,000 differential formats/);
    }],
    ['cf-twins-100k', 1024, 120, 12, (w) => expect(w).toEqual([])],
    // data validations (S18): a million rules (100,000 are written), two million ranges (a million are), a hundred thousand validations in the Excel 2010 form in a kept list (counted once, written as they are)
    ['dv-rules-1m', 1024, 120, 12, (w) => {
      expect(w).toHaveLength(21);
      expect(w[20]).toBe('xlsx.dv.dropped: 899980 more data validation item(s) were left out (the first 20 are named above).');
      expect(w[0]).toMatch(/^xlsx\.dv\.dropped: sheet "Rules": rule 100001: it is past the 100000 rules a file written here holds/);
    }],
    ['dv-ranges-2m', 1024, 120, 20, (w) => {
      expect(w.every((m) => m.startsWith('xlsx.dv.dropped: '))).toBe(true);
      expect(w[0]).toMatch(/rule 977: its ranges are past the 1000000 a file written here holds/);
    }],
    ['dv-x14-100k', 1024, 120, 20, (w) => expect(w).toEqual(["xlsx.dv.crossSheet: sheet \"Ext\": 100000 data validation(s) in the Excel 2010 form (x14, the sheet's extension list) are written back as they were; the editor does not enforce them."])],
    // 100 texts at the limit, ten of ten million characters, one of control characters: eleven are cut
    ['huge-texts', 1024, 60, 0.1, (w) => expect(w).toEqual(["11 text(s) were cut at Excel's limit of 32,767 characters."])],
  ];

  it('covers every shape', () => {
    expect(shapes.map((s) => s[0]).sort()).toEqual([...SHAPES].sort());
  });

  it.each(shapes)('%s: exported within %i MB of heap and %i seconds, to a file of at most %f MB, the same bytes twice', (shape, heapMb, timeoutSeconds, maxMb, check) => {
    const run = runChild<Result>(PROBE, [shape, 'twice'], { heapMb, timeoutMs: timeoutSeconds * 1000 });
    // (a child out of memory or out of time has no result: its status or signal says so)
    expect({ status: run.status, signal: run.signal, error: run.out.error }).toEqual({ status: 0, signal: null, error: undefined });
    expect(run.out.bytes).toBeLessThan(maxMb * MB);
    expect(run.out.identical).toBe(true);
    // the smaller shapes are validated in the child
    if (run.out.problems !== undefined) expect(run.out.problems).toEqual([]);
    check(run.out.warnings);
  }, 600_000);
});
