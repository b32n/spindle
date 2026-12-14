import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { main, runProbe } from '../../../../scripts/launch/probe-child';
import { builtReader, summarize, type ReaderResult } from '../../../../scripts/launch/probe-reader';
import { buildZip } from '../../../../scripts/launch/probe-zip';
import { basePackage, type Importer } from '../../../../scripts/launch/safety';

describe('summarize: what the reader\'s result is reduced to for the judge', () => {
  const result: ReaderResult = {
    sheets: [
      {
        cells: new Map([['0:0', 1], ['0:1', 2]]),
        threads: [{ comments: [{ text: 'ab' }, { text: 'c' }] }, { comments: [{ text: 'defg' }] }],
        opaque: { objects: [{ image: { shown: true } }, { image: { shown: false } }, {}] },
      },
      { cells: new Map() },
      { cells: new Map([['1:1', 3]]), opaque: {} },
    ],
    limitLoss: [{ label: 'a cut', count: 3 }, { label: 'a cut with no count' }],
    opaqueParts: [{ bytes: new Uint8Array(5) }, { bytes: new Uint8Array(9) }],
  };

  it('counts the cells, sheets, comments and their characters, objects, pictures drawn, and the kept parts and their bytes, and gives no model', () => {
    expect(summarize(result)).toEqual({
      model: '',
      cuts: [{ label: 'a cut', count: 3 }, { label: 'a cut with no count', count: 1 }],
      kept: { cells: 3, sheets: 3, comments: 3, commentChars: 7, objects: 3, images: 1, opaqueParts: 2, opaqueBytes: 14, opaquePartBytes: 9 },
    });
  });

  it('counts nothing for a result that kept and cut nothing', () => {
    expect(summarize({ sheets: [] })).toEqual({
      model: '',
      cuts: [],
      kept: { cells: 0, sheets: 0, comments: 0, commentChars: 0, objects: 0, images: 0, opaqueParts: 0, opaqueBytes: 0, opaquePartBytes: 0 },
    });
  });
});

describe('the reader over the built package', () => {
  it('reads a package with the shipped limits and reports what it kept, and refuses what is not a package with an ImportError', async () => {
    const reader = await builtReader();
    const outcome = await reader(buildZip(basePackage('xlsx')));
    expect(outcome.kept).toMatchObject({ cells: 1, sheets: 1, comments: 0, objects: 0 });
    expect(outcome.cuts).toEqual([]);
    await expect(reader(new Uint8Array([1, 2, 3]))).rejects.toMatchObject({ name: 'ImportError', code: 'not-a-package' });
  }, 60_000);
});

describe('runProbe', () => {
  it('gives the outcome of an import with how long it took and how far memory grew, and the error of one that threw', async () => {
    const ok: Importer = async () => ({ model: 'm', cuts: [{ label: 'x', count: 1 }] });
    const run = await runProbe(ok, new Uint8Array([1]));
    expect(run.value).toEqual({ outcome: { model: 'm', cuts: [{ label: 'x', count: 1 }] } });
    expect(run.elapsedMs).toBeGreaterThanOrEqual(0);
    expect(typeof run.growthBytes).toBe('number');
    const bad: Importer = async () => {
      throw Object.assign(new Error('too big'), { name: 'ImportError', code: 'size-limit' });
    };
    expect((await runProbe(bad, new Uint8Array([1]))).value).toEqual({ threw: { name: 'ImportError', code: 'size-limit', message: 'too big' } });
  });
});

describe('the probe child command', () => {
  it('says how to use it and exits 2 without a file', async () => {
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      expect(await main([], async () => async () => ({ model: '' }))).toBe(2);
      expect(error).toHaveBeenCalledWith('usage: probe-child.ts <package file>');
    } finally {
      error.mockRestore();
    }
  });

  it('reads the package in the file through the importer and prints the run as one line of JSON', async () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'probe-child-test-'));
    const log = jest.spyOn(console, 'log').mockImplementation(() => undefined);
    try {
      const file = path.join(dir, 'p.zip');
      writeFileSync(file, new Uint8Array([7, 8, 9]));
      const seen: number[][] = [];
      expect(await main([file], async () => async (bytes) => (seen.push([...bytes]), { model: 'seen' }))).toBe(0);
      expect(seen).toEqual([[7, 8, 9]]);
      expect(log).toHaveBeenCalledTimes(1);
      expect(JSON.parse(log.mock.calls[0][0] as string)).toMatchObject({ value: { outcome: { model: 'seen' } }, elapsedMs: expect.any(Number), growthBytes: expect.any(Number) });
    } finally {
      log.mockRestore();
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
