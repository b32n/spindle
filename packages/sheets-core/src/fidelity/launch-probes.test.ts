import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { main, type Probes } from '../../../../scripts/launch/probes';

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
