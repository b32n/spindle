import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { builtRuntime, main, type Probes } from '../../../../scripts/launch/probes';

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
