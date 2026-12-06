import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

// The corpus manifest records how each committed file was made, and the producer files (openpyxl, xlsxwriter, LibreOffice) are binaries that are never rebuilt here: so regenerating the manifest
// must give the committed bytes whatever tools this machine has, and a manifest that names a tool version the file was not made with is a test failure (S16 review 2).

const GENERATORS = path.resolve(__dirname, '../../../../fixtures/xlsx/generators');
const MANIFEST = path.resolve(__dirname, '../../../../fixtures/xlsx/manifest.json');
const python = spawnSync('python3', ['--version']).status === 0;

(python || process.env.CI ? describe : describe.skip)('fixtures/xlsx/manifest.json is what the catalog gives', () => {
  it('is byte-identical when regenerated (the check reads no tool installed here)', () => {
    const run = spawnSync('python3', [path.join(GENERATORS, 'build_all.py'), '--check'], { encoding: 'utf8' });
    expect(run.stderr).toBe('');
    expect(run.status).toBe(0);
  });

  it('records the producer versions the binaries were made with, as the catalog does, not those installed here', () => {
    const manifest = JSON.parse(fs.readFileSync(MANIFEST, 'utf8')) as { fixtures: Array<{ id: string; source: { version?: string } }> };
    const version = (id: string): string | undefined => manifest.fixtures.find((f) => f.id === id)?.source.version;
    expect(version('libreoffice-rich')).toBe('LibreOffice 25.2.3.2, openpyxl 3.1.5');
    expect(version('xlsxwriter-rich')).toBe('3.3.4');
    expect(version('openpyxl-image')).toBe('3.1.5');
  });
});
