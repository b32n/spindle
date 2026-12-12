import { spawnSync } from 'node:child_process';
import { resolve } from 'node:path';

// ---------------------------------------------------------------------------
// Hostile CSV and TSV bytes: each shape is decoded, imported, exported with every delimiter (and quote-all) and read back in a child
// process (`hostile/csv-probe.ts`) under a heap and a time limit, so "bounded" and "never a throw" are facts the process proves by
// finishing. The probe's cells are the ones the import made; `formulaCells` counts cells that hold a formula (never: a text that starts
// with = + - @ is a text).
// ---------------------------------------------------------------------------

const PROBE = resolve(__dirname, 'hostile/csv-probe.ts');

interface Out {
  encoding: string;
  bom: boolean;
  chars: number;
  error?: string;
  errorCode?: string;
  cellCount: number;
  formulaCells: number;
  cells?: Array<[number, number, unknown]>;
  roundTrips: number;
  failures: string[];
  ms: number;
}

function run(shape: string, delimiter = ',', heapMb = 1024, timeoutMs = 60_000): Out {
  const child = spawnSync(process.execPath, [`--max-old-space-size=${heapMb}`, '--import', 'tsx', PROBE, shape, delimiter === '\t' ? 'tab' : delimiter], { cwd: resolve(__dirname, '../..'), encoding: 'utf8', timeout: timeoutMs, maxBuffer: 16 * 1024 * 1024 });
  expect({ status: child.status, signal: child.signal, stderr: child.stderr ?? '' }).toEqual({ status: 0, signal: null, stderr: '' });
  return JSON.parse((child.stdout ?? '').trim().split('\n').pop() as string) as Out;
}

const DELIMITERS = [',', ';', '\t'];

describe('hostile CSV and TSV bytes, in a child process', () => {
  it('a file that is only a byte order mark is an empty sheet (UTF-8 and UTF-16)', () => {
    expect(run('bom-only')).toMatchObject({ cellCount: 0, bom: true, chars: 0 });
    expect(run('bom-utf16-only')).toMatchObject({ cellCount: 0, bom: true, encoding: 'utf-16le', chars: 0 });
  });

  it('mixed byte order marks: the first decides, the rest are characters, nothing throws', () => {
    const out = run('mixed-boms');
    expect(out).toMatchObject({ encoding: 'utf-8', bom: true, formulaCells: 0, roundTrips: 6 });
    expect(out.cells).toEqual([[0, 0, '��a'], [0, 1, 'b'], [1, 0, 1], [1, 1, 2]]);
    // (a second UTF-8 mark is dropped too, by the importer: a mark is never a column name)
    expect(run('double-bom').cells?.[0]).toEqual([0, 0, 'a']);
  });

  it.each(DELIMITERS)('an unterminated quote (%j) keeps the rest of the file in one cell', (d) => {
    const out = run('unterminated-quote', d);
    expect(out.cells).toEqual([[0, 0, 'a'], [0, 1, `b\nc${d}d\ne${d}f`]]);
    expect(out.roundTrips).toBe(6);
  });

  it('a 100 MB line imports as one cell within a 1 GB heap', () => {
    const out = run('long-line', ',', 1024, 120_000);
    expect(out).toMatchObject({ cellCount: 1, chars: 100 * 1024 * 1024 });
    expect(out.error).toBeUndefined();
  }, 150_000);

  it('text one character over the cap is refused with a size-limit ImportError, not thrown out of the import', () => {
    const out = run('over-cap', ',', 1024, 120_000);
    expect(out).toMatchObject({ errorCode: 'size-limit', cellCount: 0 });
    expect(out.error).toMatch(/too large.*limit of 100 MB/);
  }, 150_000);

  it.each(DELIMITERS)('NULs stay in the text and the cells round-trip (%j)', (d) => {
    const out = run('nuls', d);
    expect(out.cells).toEqual([[0, 0, 'a\0b'], [0, 1, 'c\0'], [1, 0, '\0'], [1, 1, '\0\0']]);
    expect(out.roundTrips).toBe(6);
  });

  it('lone surrogates in UTF-16 become U+FFFD; in UTF-8 bytes they do too', () => {
    expect(run('lone-surrogate-utf16').cells).toEqual([[0, 0, 'a'], [0, 1, '�'], [0, 2, 'b'], [1, 0, '�'], [1, 1, 'c']]);
    expect(run('lone-surrogate-utf8')).toMatchObject({ cells: [[0, 0, 'a'], [0, 1, '\ufffd\ufffd\ufffd'], [1, 0, '\ufffd\ufffd'], [1, 1, 'b']], failures: [] });
  });

  it.each(DELIMITERS)('a delimiter, a newline and a doubled quote inside quotes stay in their cell (%j)', (d) => {
    const out = run('delimiter-in-quotes', d);
    expect(out.cells).toEqual([[0, 0, `a${d}b`], [0, 1, 'c\nd'], [0, 2, 'e"f']]);
    expect(out.roundTrips).toBe(6);
  });

  it.each(DELIMITERS)('CRLF, CR and LF mixed in one file are rows (%j)', (d) => {
    const out = run('eol-mix', d);
    expect(out.cells?.map(([r, c]) => `${r}:${c}`)).toEqual(['0:0', '0:1', '1:0', '1:1', '2:0', '2:1', '3:0', '3:1', '5:0', '5:1']);
    expect(out.roundTrips).toBe(6);
  });

  it.each(DELIMITERS)('formula-like fields (=HYPERLINK, @SUM, +cmd, -2+3, tab/CR prefixed) import as text, are guarded on export, and never become formulas (%j)', (d) => {
    const out = run('formulas', d);
    expect(out.formulaCells).toBe(0);
    expect(out.cellCount).toBeGreaterThanOrEqual(14);
    expect(out.cells?.map(([, , v]) => v)).toEqual(expect.arrayContaining(['@SUM(A1:A2)', '+cmd|calc', '-2+3', '\t=1+1', '\r=1+1']));
    // the export put a quote in front of each and read back as that text, for every delimiter and for quote-all
    expect(out.roundTrips).toBe(6);
  });

  it.each([
    ['utf16le-bom', 'utf-16le', true],
    ['utf16be-bom', 'utf-16be', true],
    ['utf16le-nobom', 'utf-16le', false],
    ['utf16be-nobom', 'utf-16be', false],
  ])('%s is read as %s', (shape, encoding, bom) => {
    for (const d of DELIMITERS) {
      const out = run(shape, d);
      expect(out).toMatchObject({ encoding, bom, roundTrips: 6 });
      expect(out.cells?.slice(0, 2)).toEqual([[0, 0, 'n'], [0, 1, 'é']]);
    }
  });

  it('a TSV with tabs and newlines inside quoted fields keeps them in their cells', () => {
    const out = run('tsv-embedded', '\t');
    expect(out.cells).toEqual([[0, 0, 'a\tb'], [0, 1, 'c\nd'], [0, 2, 'e\r\nf'], [1, 0, 1], [1, 1, 2], [1, 2, 3]]);
    expect(out.roundTrips).toBe(6);
  });
});
