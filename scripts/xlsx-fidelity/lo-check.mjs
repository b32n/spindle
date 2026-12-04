// Local second opinion on what the XLSX package writer writes (plan A4, S14): for each fixture of the corpus (`fixtures/xlsx`) and the e2e
// fixtures, the file is read with the built editor (`@b32nio/spindle-sheets-core`: run `npm run build` first), written again with
// `exportToXlsx`, and BOTH files are opened by headless LibreOffice and saved as CSV, one per sheet, with each cell as shown. The
// run passes when LibreOffice opens the re-export and shows what it shows for the original (same sheets, same text in every cell).
// It also runs the package validator's cheap cousin: the re-export must be a zip that LibreOffice does not refuse.
//
// NOT part of CI (the Playwright image has no LibreOffice): a developer or an agent runs it in a checkout that has `soffice`.
// It says nothing about Excel: Excel is stricter than LibreOffice, and nothing here has been opened by it (D8 of the plan).
//
//   node scripts/xlsx-fidelity/lo-check.mjs [--out <dir>] [--only id,id] [--artifacts <dir>]
//
// `--artifacts <dir>` also writes the re-exports of the ten files D8 asks Bharat to open in Excel (`fixtures/xlsx/real-app-checks.md`) and a
// generated 20,000 x 10 one (never committed), named as that ledger names them.
// Exit status 1 when any file is refused by LibreOffice or shows other values after the round trip; 2 when soffice is missing.
import { spawnSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const args = process.argv.slice(2);
const option = (name) => {
  const i = args.indexOf(name);
  return i === -1 ? undefined : args.splice(i, 2)[1];
};
const out = path.resolve(option('--out') ?? mkdtempSync(path.join(os.tmpdir(), 'xlsx-lo-check-')));
const only = option('--only')?.split(',');
const artifacts = option('--artifacts');
mkdirSync(out, { recursive: true });

const run = (cmd, argv) => spawnSync(cmd, argv, { encoding: 'utf8', timeout: 180_000 });
if (run('soffice', ['--version']).status !== 0) {
  console.error('soffice is not available: nothing was checked');
  process.exit(2);
}

const core = await import('@b32nio/spindle-sheets-core');

/** The nine files of the D8 ledger that are fixtures re-exported (the tenth is generated below): the fixture each one is made from. */
const D8 = ['styles-theme', 'number-formats', 'formulas-modern', 'comments', 'filters-sort', 'links', 'layout', 'sheet-properties', 'names-scopes'];

/**
 * Differences that are known and not the writer's: the fixture, and why LibreOffice shows something else for the re-export. A difference of a
 * file that is not here fails the run, and an entry that no longer differs is reported (the table must stay true).
 */
const EXPECTED = {
  'cell-types': 'an error value in a plain cell is held by the editor as text and written as text (a t="e" #REF! is shown by LibreOffice as #NAME?, the text as #REF!)',
  tables: 'the table definitions (ListObjects) are not written yet, so the structured references of the formulas have no table to name (opaque parts, S15)',
  'pivots-slicers': 'the pivot table is not written yet: LibreOffice draws its cells from the pivot definition, which the re-export lacks (opaque parts, S15)',
  'xlsxwriter-rich': 'the file spells SORT `_xlfn.SORT`, which LibreOffice does not know (#NAME?); the writer spells it `_xlfn._xlws.SORT`, so the re-export shows the sorted results',
};

const manifest = JSON.parse(readFileSync(path.join(root, 'fixtures/xlsx/manifest.json'), 'utf8')).fixtures;
const files = [];
for (const f of manifest) {
  if (f.generatedAtRuntime || f.expectImportError || f.id.startsWith('edge-')) continue;
  files.push({ id: f.id, file: path.join(root, 'fixtures/xlsx', f.filename) });
}
for (const name of readdirSync(path.join(root, 'e2e/fixtures')).filter((n) => /\.xlsx$/i.test(n))) files.push({ id: `e2e:${name.replace(/\.xlsx$/i, '')}`, file: path.join(root, 'e2e/fixtures', name) });
const chosen = files.filter((f) => only === undefined || only.includes(f.id));

/** LibreOffice's CSV of every sheet (cells as shown, `,` `"` UTF-8), by sheet name; `undefined` when LibreOffice refuses the file. */
function csvOf(file, dir) {
  const profile = mkdtempSync(path.join(os.tmpdir(), 'lo-profile-'));
  mkdirSync(dir, { recursive: true });
  try {
    const conv = run('soffice', [`-env:UserInstallation=file://${profile}`, '--headless', '--convert-to', 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1', '--outdir', dir, file]);
    if (conv.status !== 0) return undefined;
  } finally {
    rmSync(profile, { recursive: true, force: true });
  }
  const base = path.basename(file).replace(/\.[^.]+$/, '');
  const sheets = new Map();
  for (const name of readdirSync(dir)) {
    if (name.startsWith(`${base}-`) && name.endsWith('.csv')) sheets.set(name.slice(base.length + 1, -4), readFileSync(path.join(dir, name), 'utf8'));
  }
  return sheets;
}

async function reexport(id, file) {
  const wb = new core.WorkbookImpl(id, id);
  await core.importFromXlsx(new Uint8Array(readFileSync(file)), wb);
  const warnings = [];
  const bytes = await core.exportToXlsx(wb, { onWarning: (m) => warnings.push(m) });
  return { bytes, warnings };
}

let failed = 0;
for (const { id, file } of chosen) {
  const dir = path.join(out, id.replace(/[^\w-]/g, '_'));
  mkdirSync(dir, { recursive: true });
  const { bytes, warnings } = await reexport(id, file);
  const written = path.join(dir, `${path.basename(file).replace(/\.[^.]+$/, '')}.reexport.xlsx`);
  writeFileSync(written, bytes);
  const original = path.join(dir, path.basename(file));
  copyFileSync(file, original);
  const before = csvOf(original, path.join(dir, 'before'));
  const after = csvOf(written, path.join(dir, 'after'));
  let verdict = 'ok  ';
  const notes = [];
  if (after === undefined) {
    verdict = 'FAIL';
    notes.push('LibreOffice refused the re-export');
  } else if (before === undefined) {
    notes.push('LibreOffice refused the original: nothing to compare with');
  } else {
    const names = [...before.keys()];
    if (names.join('\u0000') !== [...after.keys()].join('\u0000')) {
      verdict = 'FAIL';
      notes.push(`sheets differ: ${names.join(', ')} -> ${[...after.keys()].join(', ')}`);
    }
    for (const name of names) {
      if (after.get(name) !== before.get(name)) {
        verdict = 'FAIL';
        const a = (before.get(name) ?? '').split('\n');
        const b = (after.get(name) ?? '').split('\n');
        const at = a.findIndex((line, i) => line !== b[i]);
        notes.push(`sheet "${name}": line ${at + 1} differs: ${JSON.stringify(a[at])} -> ${JSON.stringify(b[at])}`);
      }
    }
  }
  const expected = EXPECTED[id];
  if (verdict === 'FAIL' && expected !== undefined) {
    verdict = 'ok* ';
    notes.push(`expected: ${expected}`);
  } else if (verdict === 'ok  ' && expected !== undefined) {
    verdict = 'FAIL';
    notes.push('listed as expected to differ, and it does not: remove it from EXPECTED');
  }
  if (verdict === 'FAIL') failed++;
  console.log(`${verdict} ${id}: ${[...(before?.keys() ?? [])].length} sheet(s), ${warnings.length} export warning(s)${notes.length ? `; ${notes.join('; ')}` : ''}`);
  if (artifacts !== undefined && D8.includes(id)) {
    mkdirSync(artifacts, { recursive: true });
    writeFileSync(path.join(artifacts, `${D8.indexOf(id) + 1}-${id}.xlsx`), bytes);
  }
}

if (artifacts !== undefined) {
  // the tenth: a generated 20,000 x 10 workbook with styles, formulas, text and dates (built here, never committed)
  const wb = new core.WorkbookImpl('big', 'big');
  for (let r = 0; r < 20_000; r++) {
    for (let c = 0; c < 10; c++) {
      if (c % 4 === 0) wb.setCellValue(undefined, r, c, r * c);
      else if (c % 4 === 1) wb.setCellValue(undefined, r, c, `text ${r % 5000}`);
      else if (c % 4 === 2) wb.setFormula(undefined, r, c, `=A${r + 1}*2`);
      else wb.setCellValue(undefined, r, c, r % 2 === 0);
    }
  }
  const bytes = await core.exportToXlsx(wb);
  writeFileSync(path.join(artifacts, '10-generated-20k-x-10.xlsx'), bytes);
  console.log(`artifacts in ${path.resolve(artifacts)}`);
}
console.log(`${chosen.length - failed} of ${chosen.length} files shown as before; output in ${out}`);
process.exit(failed > 0 ? 1 : 0);
