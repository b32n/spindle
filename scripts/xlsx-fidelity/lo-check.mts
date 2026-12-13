// Local second opinion on what the XLSX package writer writes (plan A4, S14): for each fixture of the corpus (`fixtures/xlsx`) and the e2e
// fixtures, the file is read with the built editor (`@b32nio/spindle-sheets-core`: run `npm run build` first), written again with
// `exportToXlsx`, and BOTH files are opened by headless LibreOffice and saved as CSV, one per sheet, with each cell as shown. The
// run passes when LibreOffice opens the re-export and shows what it shows for the original (same sheets, same text in every cell).
// It also runs the package validator's cheap cousin: the re-export must be a zip that LibreOffice does not refuse.
//
// NOT part of CI (the Playwright image has no LibreOffice): a developer or an agent runs it in a checkout that has `soffice`.
// It says nothing about Excel: Excel is stricter than LibreOffice, and nothing here has been opened by it (D8 of the plan).
//
//   npx tsx scripts/xlsx-fidelity/lo-check.mts [--out <dir>] [--only id,id] [--artifacts <dir>] [--edge]
//
// `--artifacts <dir>` also writes the re-exports of the ten files D8 asks Bharat to open in Excel (`fixtures/xlsx/real-app-checks.md`) and a
// generated 20,000 x 10 one (never committed), named as that ledger names them. `--edge` (with `--artifacts`) also writes the seven edge workbooks
// the importer reads, written again (`<id>.reexport.xlsx`), and opens them and the generated file: the last eight of the 93 files the ledger counts.
// Exit status 1 when any file is refused by LibreOffice or shows other values after the round trip; 2 when soffice is missing.
//
// This file is the glue only: it starts `soffice`, reads and writes files and prints. What decides anything (the files chosen, the options, the comparison
// and its verdict, the known differences, the generated workbook) is in `packages/sheets-core/src/fidelity/lo-check-logic.ts`, run and measured by jest.
import { spawnSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { artifactName, chooseFiles, D8_EDITED, EDGE_REEXPORTS, edgeArtifactName, editedArtifactName, fileLine, fillBigWorkbook, judge, outputDirName, parseOptions, sheetsOf, summaryLine } from '../../packages/sheets-core/src/fidelity/lo-check-logic';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const options = parseOptions(process.argv.slice(2));
const out = path.resolve(options.out ?? mkdtempSync(path.join(os.tmpdir(), 'xlsx-lo-check-')));
mkdirSync(out, { recursive: true });

const run = (cmd: string, argv: string[]) => spawnSync(cmd, argv, { encoding: 'utf8', timeout: 180_000 });
if (run('soffice', ['--version']).status !== 0) {
  console.error('soffice is not available: nothing was checked');
  process.exit(2);
}

const core = await import('@b32nio/spindle-sheets-core');
const manifest = JSON.parse(readFileSync(path.join(root, 'fixtures/xlsx/manifest.json'), 'utf8')).fixtures;
const chosen = chooseFiles(manifest, readdirSync(path.join(root, 'e2e/fixtures')), root, options.only);

/** LibreOffice's CSV of every sheet (cells as shown, `,` `"` UTF-8), by sheet name; `undefined` when LibreOffice refuses the file. */
function csvOf(file: string, dir: string): Map<string, string> | undefined {
  const profile = mkdtempSync(path.join(os.tmpdir(), 'lo-profile-'));
  mkdirSync(dir, { recursive: true });
  try {
    const conv = run('soffice', [`-env:UserInstallation=file://${profile}`, '--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1', '--outdir', dir, file]);
    if (conv.status !== 0) return undefined;
  } finally {
    rmSync(profile, { recursive: true, force: true });
  }
  return sheetsOf(path.basename(file).replace(/\.[^.]+$/, ''), readdirSync(dir), (name) => readFileSync(path.join(dir, name), 'utf8'));
}

async function reexport(id: string, file: string) {
  const wb = new core.WorkbookImpl(id, id);
  await core.importFromXlsx(new Uint8Array(readFileSync(file)), wb);
  const warnings: string[] = [];
  const bytes = await core.exportToXlsx(wb, { onWarning: (m: string) => warnings.push(m) });
  return { bytes, warnings };
}

let failed = 0;
for (const { id, file } of chosen) {
  const dir = path.join(out, outputDirName(id));
  mkdirSync(dir, { recursive: true });
  const { bytes, warnings } = await reexport(id, file);
  const written = path.join(dir, `${path.basename(file).replace(/\.[^.]+$/, '')}.reexport.xlsx`);
  writeFileSync(written, bytes);
  const original = path.join(dir, path.basename(file));
  copyFileSync(file, original);
  const before = csvOf(original, path.join(dir, 'before'));
  const after = csvOf(written, path.join(dir, 'after'));
  const verdict = judge(id, before, after);
  if (verdict.verdict === 'FAIL') failed++;
  console.log(fileLine(verdict, id, before?.size ?? 0, warnings.length));
  const name = artifactName(id);
  if (options.artifacts !== undefined && name !== undefined) {
    mkdirSync(options.artifacts, { recursive: true });
    writeFileSync(path.join(options.artifacts, name), bytes);
  }
}

if (options.artifacts !== undefined) {
  // 22 and after: a fixture opened, edited (rows and columns inserted or deleted) and written again; LibreOffice must open them too
  const manifestFiles = new Map(chosen.map((c) => [c.id, c.file]));
  for (const [i, entry] of D8_EDITED.entries()) {
    const file = manifestFiles.get(entry.fixture) ?? path.join(root, 'fixtures/xlsx', `${entry.fixture}.xlsx`);
    const wb = new core.WorkbookImpl(entry.fixture, entry.fixture);
    await core.importFromXlsx(new Uint8Array(readFileSync(file)), wb);
    entry.edit(wb as never);
    const warnings: string[] = [];
    const bytes = await core.exportToXlsx(wb, { onWarning: (m: string) => warnings.push(m) });
    const target = path.join(options.artifacts, editedArtifactName(i));
    mkdirSync(options.artifacts, { recursive: true });
    writeFileSync(target, bytes);
    const shown = csvOf(target, path.join(out, `edited-${entry.name}`));
    if (shown === undefined) failed++;
    console.log(`${shown === undefined ? 'FAIL' : 'ok  '} ${editedArtifactName(i)}: ${entry.what}; ${warnings.length} export warning(s)${warnings.length ? `: ${warnings.map((w) => w.slice(0, 160)).join(' | ')}` : ''}`);
  }
  // the tenth: a generated 20,000 x 10 workbook with styles, formulas, text and dates (built here, never committed)
  const wb = new core.WorkbookImpl('big', 'big');
  fillBigWorkbook(wb, 20_000);
  const bigFile = path.join(options.artifacts, '10-generated-20k-x-10.xlsx');
  writeFileSync(bigFile, await core.exportToXlsx(wb));
  if (options.edge) {
    // the seven edge workbooks the importer reads, written again, and the generated file: LibreOffice must open them (no comparison: they are hostile or generated)
    const extra = EDGE_REEXPORTS.map((id) => ({ name: edgeArtifactName(id), from: id }));
    for (const { name, from } of extra) {
      const { bytes, warnings } = await reexport(from, path.join(root, 'fixtures/xlsx', `${from}.xlsx`));
      writeFileSync(path.join(options.artifacts, name), bytes);
      const shown = csvOf(path.join(options.artifacts, name), path.join(out, `edge-${from}`));
      if (shown === undefined) failed++;
      console.log(`${shown === undefined ? 'FAIL' : 'ok  '} ${name}: edge workbook written again; ${warnings.length} export warning(s)`);
    }
    const shownBig = csvOf(bigFile, path.join(out, 'edge-generated-20k'));
    if (shownBig === undefined) failed++;
    console.log(`${shownBig === undefined ? 'FAIL' : 'ok  '} 10-generated-20k-x-10.xlsx: generated, opened`);
  }
  console.log(`artifacts in ${path.resolve(options.artifacts)}`);
}
console.log(summaryLine(chosen.length, failed, out));
process.exit(failed > 0 ? 1 : 0);
