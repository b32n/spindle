import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { exportCorpus, main, realIo, type DocsCore, type ExportDocxIo } from '../../../../scripts/launch/export-docx';

const root = path.resolve(__dirname, '../../../..');

/** A core whose importer refuses any file that starts with `bad` and whose export notes follow the file's first byte. */
const fakeCore = (): DocsCore => ({
  DocumentImpl: class {
    constructor(public id: string) {}
  },
  importFromDocx: async (bytes) => {
    if (bytes[0] === 98) throw new Error('refused by the importer');
  },
  exportToDocx: async (doc) => ({
    bytes: new Uint8Array([1, 2, 3]),
    warnings: (doc as { id: string }).id === 'noted' ? ['a', 'b'] : [],
  }),
});

describe('export-docx', () => {
  it('writes each fixture the importer takes, lists the ones it refuses and counts the export notes', async () => {
    const written: Record<string, Uint8Array> = {};
    const io = {
      readFile: (f: string) => new Uint8Array([path.basename(f).startsWith('bad') ? 98 : 97]),
      writeFile: (f: string, b: Uint8Array) => {
        written[f] = b;
      },
    };
    const result = await exportCorpus(
      [
        { id: 'plain', filename: 'plain.docx' },
        { id: 'noted', filename: 'noted.docx' },
        { id: 'bad', filename: 'bad.docx' },
      ],
      fakeCore(),
      io,
      '/in',
      '/out'
    );
    expect(result).toEqual({
      written: ['plain.docx', 'noted.docx'],
      refused: [{ id: 'bad', message: 'refused by the importer' }],
      warnings: { 'noted.docx': 2 },
    });
    expect(Object.keys(written)).toEqual(['/out/plain.docx', '/out/noted.docx']);
  });

  const fakeIo = (over: Partial<ExportDocxIo> = {}) => {
    const logs: string[] = [];
    const errors: string[] = [];
    const dirs: string[] = [];
    const io: ExportDocxIo = {
      log: (l) => logs.push(l),
      error: (l) => errors.push(l),
      readFile: (f) =>
        f.endsWith('manifest.json')
          ? new TextEncoder().encode(JSON.stringify({ fixtures: [{ id: 'noted', filename: 'noted.docx' }, { id: 'bad', filename: 'bad.docx' }] }))
          : new Uint8Array([f.includes('bad') ? 98 : 97]),
      writeFile: () => undefined,
      mkdir: (d) => dirs.push(d),
      loadCore: async () => fakeCore(),
      ...over,
    };
    return { io, logs, errors, dirs };
  };

  it('prints what it wrote and what it refused', async () => {
    const { io, logs, dirs } = fakeIo();
    expect(await main(['out'], '/repo', io)).toBe(0);
    expect(dirs).toEqual([path.resolve('out')]);
    expect(logs).toEqual([
      'wrote noted.docx (2 export note(s))',
      'refused bad: refused by the importer',
      `1 written, 1 refused, in ${path.resolve('out')}`,
    ]);
  });

  it('prints a plain name when the export has no notes', async () => {
    const { io, logs } = fakeIo({
      readFile: (f) =>
        f.endsWith('manifest.json') ? new TextEncoder().encode(JSON.stringify({ fixtures: [{ id: 'plain', filename: 'p.docx' }] })) : new Uint8Array([97]),
    });
    expect(await main(['out'], '/repo', io)).toBe(0);
    expect(logs[0]).toBe('wrote plain.docx');
  });

  it('wants exactly one directory and says what went wrong', async () => {
    for (const argv of [[], ['a', 'b'], ['--x']]) {
      const { io, errors } = fakeIo();
      expect(await main(argv, '/repo', io)).toBe(2);
      expect(errors).toEqual(['usage: npm run launch:export-docx -- <output directory>']);
    }
    const { io, errors } = fakeIo({ readFile: () => { throw new Error('no manifest'); } });
    expect(await main(['out'], '/repo', io)).toBe(2);
    expect(errors).toEqual(['no manifest']);
  });

  it('exports the whole DOCX corpus with the built editor: the two edge files that cannot be opened are refused', async () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-docx-'));
    try {
      const io = realIo();
      const logs: string[] = [];
      io.log = (l) => logs.push(l);
      expect(await main([dir], root, io)).toBe(0);
      const files = readdirSync(dir).sort();
      expect(files).toHaveLength(21);
      expect(files).toContain('kitchen-sink.docx');
      expect(logs.filter((l) => l.startsWith('refused')).map((l) => l.split(':')[0])).toEqual(['refused edge-no-body', 'refused edge-zip-bomb']);
      expect(readFileSync(path.join(dir, 'kitchen-sink.docx')).subarray(0, 2).toString()).toBe('PK');
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 120_000);

  it('the real io writes, reads and prints', () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-docx-io-'));
    try {
      const io = realIo();
      const sub = path.join(dir, 'a/b');
      io.mkdir(sub);
      expect(existsSync(sub)).toBe(true);
      io.writeFile(path.join(sub, 'x.bin'), new Uint8Array([1, 2]));
      expect([...io.readFile(path.join(sub, 'x.bin'))]).toEqual([1, 2]);
      writeFileSync(path.join(dir, 'y'), '');
      const log = jest.spyOn(console, 'log').mockImplementation(() => undefined);
      const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
      io.log('l');
      io.error('e');
      expect(log).toHaveBeenCalledWith('l');
      expect(error).toHaveBeenCalledWith('e');
      log.mockRestore();
      error.mockRestore();
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
