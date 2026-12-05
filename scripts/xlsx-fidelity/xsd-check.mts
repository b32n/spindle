// A LOCAL check of what the XLSX package writer writes against the ECMA-376 transitional schemas themselves (not part of CI: it needs the schema
// files, `python3` with `lxml`, and the built editor). It writes, into a folder,
//   - the re-export of every fixture of the corpus (`fixtures/xlsx`) and of the e2e fixtures (read by the editor, written again), the ten files of the D8 ledger among them,
//   - the 20,000 x 10 generated workbook of the ledger,
//   - the packages the writer makes for the seeded hostile models of `packages/io/src/xlsx/write/hostile/fuzz.ts` (300 by default),
// and runs `xsd-validate.py` over the folder. It says nothing about Excel (D8).
//
//   npm run build && npx tsx scripts/xlsx-fidelity/xsd-check.mts <schemas-folder> [--out <dir>] [--seeds <n>]
//
// `<schemas-folder>` holds `transitional/` and `opc/` (see `packages/io/src/xlsx/schema/README.md`). Exit status: that of `xsd-validate.py`.
// This file is the glue only: it reads and writes files and starts the validator; the models are `fuzz.ts` and the files chosen are `lo-check-logic.ts`, both run and measured by jest.
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { exportXlsx } from '../../packages/io/src/xlsx/writer';
import { fuzzModel } from '../../packages/io/src/xlsx/write/hostile/fuzz';
import { chooseFiles, fillBigWorkbook, outputDirName } from '../../packages/sheets-core/src/fidelity/lo-check-logic';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const args = process.argv.slice(2);
const schemas = args.find((a) => !a.startsWith('--') && args[args.indexOf(a) - 1] !== '--out' && args[args.indexOf(a) - 1] !== '--seeds');
const option = (name: string): string | undefined => (args.includes(name) ? args[args.indexOf(name) + 1] : undefined);
if (schemas === undefined) {
  console.error('usage: xsd-check.mts <schemas-folder> [--out <dir>] [--seeds <n>]');
  process.exit(2);
}
const out = path.resolve(option('--out') ?? mkdtempSync(path.join(os.tmpdir(), 'xlsx-xsd-check-')));
mkdirSync(out, { recursive: true });

const core = await import('@b32nio/spindle-sheets-core');
const manifest = JSON.parse(readFileSync(path.join(root, 'fixtures/xlsx/manifest.json'), 'utf8')).fixtures;
for (const { id, file } of chooseFiles(manifest, readdirSync(path.join(root, 'e2e/fixtures')), root, undefined)) {
  const wb = new core.WorkbookImpl(id, id);
  await core.importFromXlsx(new Uint8Array(readFileSync(file)), wb);
  writeFileSync(path.join(out, `fixture-${outputDirName(id)}.xlsx`), await core.exportToXlsx(wb));
}
const big = new core.WorkbookImpl('big', 'big');
fillBigWorkbook(big, 20_000);
writeFileSync(path.join(out, 'generated-20k-x-10.xlsx'), await core.exportToXlsx(big));
const seeds = Number(option('--seeds') ?? 300);
for (let seed = 1; seed <= seeds; seed++) writeFileSync(path.join(out, `fuzz-${seed}.xlsx`), await exportXlsx({ ...fuzzModel(seed), onWarning: () => undefined }));
console.log(`wrote ${readdirSync(out).length} files to ${out}`);
const run = spawnSync('python3', ['-I', path.join(here, 'xsd-validate.py'), path.resolve(schemas), out], { stdio: 'inherit' });
process.exit(run.status ?? 2);
