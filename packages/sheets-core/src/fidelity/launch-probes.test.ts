import type { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { ISOLATED_HEAP_MB, builtRuntime, isolatedRunner, main, type Probes } from '../../../../scripts/launch/probes';

describe('the probes command', () => {
  const probes: Probes = { safety: { controls: [], cells: [] }, roundtrip: [] };

  it('writes what it collected to the file after --out and exits 0', async () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-probes-cmd-'));
    try {
      const out = path.join(dir, 'p.json');
      expect(await main(['--out', out], async () => probes)).toBe(0);
      expect(JSON.parse(readFileSync(out, 'utf8'))).toEqual(probes);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('says how to use it and exits 2 without a file', async () => {
    const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      expect(await main([], async () => probes)).toBe(2);
      expect(await main(['--out'], async () => probes)).toBe(2);
      expect(error).toHaveBeenCalledWith('usage: probes.ts --out <file.json>');
    } finally {
      error.mockRestore();
    }
  });
});

describe('the runtime the probes give the safety run', () => {
  // the zip library the importers load: the same module instance the runtime switches
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  const jszip = require('jszip') as { support: { nodebuffer: boolean }; loadAsync(bytes: Uint8Array): Promise<unknown> };

  it('reads the limits the built importers ship', async () => {
    const { limits } = await builtRuntime();
    expect(limits).toMatchObject({ maxPackageBytes: 100 * 1024 * 1024, maxEntries: 20_000, maxTotalBytes: 1024 * 1024 * 1024, maxPartBytes: 500 * 1024 * 1024, maxXmlPartBytes: 256 * 1024 * 1024, maxRatio: 200, ratioFloorBytes: 16 * 1024 * 1024 });
  });

  it('switches the zip library decoder for a run and puts it back, whichever way the run ends', async () => {
    const { withDecoder } = await builtRuntime();
    const before = jszip.support.nodebuffer;
    const seen: boolean[] = [];
    expect(await (withDecoder as NonNullable<typeof withDecoder>)(true, async () => (seen.push(jszip.support.nodebuffer), 'a'))).toBe('a');
    expect(await (withDecoder as NonNullable<typeof withDecoder>)(false, async () => (seen.push(jszip.support.nodebuffer), 'b'))).toBe('b');
    expect(seen).toEqual([false, true]);
    expect(jszip.support.nodebuffer).toBe(before);
    await expect((withDecoder as NonNullable<typeof withDecoder>)(true, async () => { throw new Error('the run broke'); })).rejects.toThrow('the run broke');
    expect(jszip.support.nodebuffer).toBe(before);
  });

  it('refuses to run a probe when the switch did not take (a second copy of the library, or one that decodes the same either way)', async () => {
    const { withDecoder } = await builtRuntime();
    const before = jszip.support.nodebuffer;
    const spy = jest.spyOn(jszip, 'loadAsync').mockResolvedValue({ files: { '\ufffd': {} } });
    let ran = false;
    try {
      await expect((withDecoder as NonNullable<typeof withDecoder>)(true, async () => { ran = true; })).rejects.toThrow('the zip library\'s decoder did not switch (an overlong A listed as "\ufffd")');
      expect(ran).toBe(false);
    } finally {
      spy.mockRestore();
    }
    expect(jszip.support.nodebuffer).toBe(before);
  });
});

describe('the runner of a probe in a process of its own', () => {
  const given = { value: { outcome: { model: '', cuts: [{ label: 'x', count: 2 }] } }, elapsedMs: 12, growthBytes: 3_456 };
  type Spawned = { command: string; args: string[]; options: Record<string, unknown>; file: string; exists: boolean; bytes: number[] };
  /** A process runner that answers `reply`, and notes what it was asked and that the package was in the file when it was. */
  const fake = (reply: Record<string, unknown>): { spawn: typeof spawnSync; seen: Spawned[] } => {
    const seen: Spawned[] = [];
    const spawn = ((command: string, args: string[], options: Record<string, unknown>) => {
      const file = args[args.length - 1];
      seen.push({ command, args, options, file, exists: existsSync(file), bytes: [...readFileSync(file)] });
      return reply;
    }) as unknown as typeof spawnSync;
    return { spawn, seen };
  };

  it('writes the package to a file, runs the probe child on it in a heap of the documented size, reads the line it prints, and removes the file', async () => {
    const { spawn, seen } = fake({ status: 0, signal: null, stdout: `a line of noise\n${JSON.stringify(given)}\n`, stderr: '' });
    expect(await isolatedRunner(spawn, 5_000)(new Uint8Array([4, 5, 6]))).toEqual(given);
    expect(seen).toHaveLength(1);
    expect(seen[0]).toMatchObject({ command: process.execPath, exists: true, bytes: [4, 5, 6] });
    expect(seen[0].args.slice(0, 3)).toEqual([`--max-old-space-size=${ISOLATED_HEAP_MB}`, '--import', 'tsx']);
    expect(seen[0].args[3]).toBe('scripts/launch/probe-child.ts');
    expect(seen[0].options).toMatchObject({ timeout: 5_000, killSignal: 'SIGKILL', encoding: 'utf8' });
    expect(existsSync(seen[0].file)).toBe(false);
  });

  it('is an end of its own, an error that is not an ImportError, when the process fails: it exits with a status, prints nothing readable, is killed, or does not start', async () => {
    const ended = async (reply: Record<string, unknown>) => ((await isolatedRunner(fake(reply).spawn, 7_000)(new Uint8Array([1]))).value as { threw: { name: string; code: unknown; message: string } }).threw;
    expect(await ended({ status: 1, signal: null, stdout: '', stderr: 'first\nthe last line\n' })).toEqual({ name: 'Error', code: undefined, message: 'the probe process did not give an end (exit status 1: the last line; bound 7 s)' });
    // (a line a process printed before it failed is not its end)
    expect((await ended({ status: 3, signal: null, stdout: `${JSON.stringify(given)}\n`, stderr: 'it broke afterwards' })).message).toBe('the probe process did not give an end (exit status 3: it broke afterwards; bound 7 s)');
    expect((await ended({ status: 0, signal: null, stdout: 'not json\n', stderr: '' })).message).toBe('the probe process did not give an end (exit status 0; bound 7 s)');
    expect((await ended({ status: null, signal: 'SIGKILL', stdout: '' })).message).toBe('the probe process did not give an end (killed by SIGKILL; bound 7 s)');
    expect((await ended({ status: null, signal: 'SIGKILL', error: new Error('spawnSync node ETIMEDOUT'), stdout: null, stderr: null })).message).toBe('the probe process did not give an end (spawnSync node ETIMEDOUT; bound 7 s)');
    expect((await ended({ status: 2, signal: null })).message).toBe('the probe process did not give an end (exit status 2; bound 7 s)');
    const none = await isolatedRunner(fake({ status: 1, signal: null }).spawn)(new Uint8Array([1]));
    expect(none).toMatchObject({ elapsedMs: 0, growthBytes: 0 });
  });

  it('removes the file when the process runner itself breaks', async () => {
    let file = '';
    const spawn = ((_c: string, args: string[]) => {
      file = args[args.length - 1];
      throw new Error('no process');
    }) as unknown as typeof spawnSync;
    await expect(isolatedRunner(spawn)(new Uint8Array([1]))).rejects.toThrow('no process');
    expect(existsSync(file)).toBe(false);
  });

  it('runs a real package through the real child: the outcome of the reader, and a time and a growth', async () => {
    const { basePackage } = await import('../../../../scripts/launch/safety');
    const { buildZip } = await import('../../../../scripts/launch/probe-zip');
    const run = await (await builtRuntime()).isolated?.(buildZip(basePackage('xlsx')));
    expect(run).toMatchObject({ value: { outcome: { model: '', cuts: [], kept: { cells: 1, sheets: 1 } } } });
    expect(run?.elapsedMs).toBeGreaterThanOrEqual(0);
    expect(run?.growthBytes).toBeGreaterThanOrEqual(0);
    const bad = await (await builtRuntime()).isolated?.(new Uint8Array([1, 2, 3]));
    expect(bad?.value).toMatchObject({ threw: { name: 'ImportError', code: 'not-a-package' } });
  }, 120_000);
});
