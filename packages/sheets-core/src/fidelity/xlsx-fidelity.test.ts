import path from 'node:path';
import { describeOutcome, runHarness } from '../../../../scripts/fidelity-core/harness';
import { XLSX_KINDS, runXlsxFixture } from '../../../../scripts/xlsx-fidelity/run';
import { CLAIMED_IDS, LOSS_TESTS } from '../../../../scripts/xlsx-fidelity/loss-claims';
import { toXlsxReport } from '../../../../scripts/xlsx-fidelity/report';
import { DESIGNED_REFUSALS } from '../../../../scripts/xlsx-fidelity/refusals';
import {
  XLSX_FIXTURES_DIR,
  XLSX_MANIFEST_OPTIONS,
  loadXlsxManifest,
} from '../../../../scripts/xlsx-fidelity';
import { xlsxAdapter } from '../../../../scripts/xlsx-fidelity/run';
import { readFileSync } from 'node:fs';
import { sourceApi } from './support';

// Run with XLSX_FIDELITY_UPDATE=1 to rewrite the goldens (same as `npm run sheets:xlsx-fidelity:update`).
const update = process.env.XLSX_FIDELITY_UPDATE === '1';

describe('XLSX fidelity corpus (sheets-core source)', () => {
  const manifest = loadXlsxManifest();
  let run: Awaited<ReturnType<typeof runHarness<Awaited<ReturnType<typeof runXlsxFixture>>>>>;

  beforeAll(async () => {
    run = await runHarness({
      adapter: xlsxAdapter(sourceApi),
      fixturesDir: XLSX_FIXTURES_DIR,
      manifestOptions: XLSX_MANIFEST_OPTIONS,
      update,
    });
  }, 300_000);

  it('has no orphaned goldens', () => {
    expect(run.orphanGoldens).toEqual([]);
  });

  const committed = manifest.fixtures
    .filter((f) => !f.generatedAtRuntime)
    .map((f) => f.id)
    .sort();

  it.each(committed)('%s matches its goldens', (id) => {
    const outcome = run.fixtures.find((f) => f.entry.id === id);
    expect(outcome).toBeDefined();
    if (!outcome) return;
    expect(describeOutcome(outcome, XLSX_KINDS)).toEqual([]);
    for (const kind of XLSX_KINDS)
      expect(['match', 'created', 'updated']).toContain(outcome.status[kind]);
  });

  it('records the importer behaviour the manifest expects for the damaged files', () => {
    for (const o of run.fixtures.filter((f) => f.entry.expectImportError))
      expect({ id: o.entry.id, threw: o.result.model.importError !== null }).toEqual({
        id: o.entry.id,
        threw: true,
      });
  });

  it('refuses each file the manifest expects to fail for the reason the table of designed refusals names: the ImportError code and a fragment of its message', () => {
    // the files of the manifest that expect the error and are committed (the zip bomb is built at run time and is not in the corpus)
    const expecting = run.fixtures.filter((f) => f.entry.expectImportError).map((f) => f.entry.id).sort();
    expect(expecting).toEqual(Object.keys(DESIGNED_REFUSALS).sort());
    for (const o of run.fixtures.filter((f) => f.entry.expectImportError)) {
      const want = DESIGNED_REFUSALS[o.entry.id];
      expect({ id: o.entry.id, code: o.result.importErrorCode }).toEqual({ id: o.entry.id, code: want.code });
      expect({ id: o.entry.id, fragment: o.result.model.importError?.includes(want.fragment) }).toEqual({ id: o.entry.id, fragment: true });
    }
    // every other file imports, so none has a code
    for (const o of run.fixtures.filter((f) => !f.entry.expectImportError)) expect(o.result.importErrorCode).toBeUndefined();
  });

  it('reads L7 as met: 0 differences, nothing failed, no skip but the four refusals by design, which it names', () => {
    const l7 = toXlsxReport(run).scoreboard.find((r) => r.id === 'L7');
    expect(l7?.status).toBe('met');
    expect(l7?.measured).toBe(
      '0 differences in 0 of 59 round-tripped files; 4 refused by design (edge-truncated-zip, edge-no-workbook, edge-encrypted, edge-legacy-xls), 0 skipped (import error), 0 failed; inclusive: 0 differences over all 63 files with 4 refused'
    );
  });

  it('counts the parts of a refused zip as refused (the manifest expects the error), never as unaccounted, and every other file has none refused', () => {
    const noWorkbook = run.fixtures.find((f) => f.entry.id === 'edge-no-workbook');
    expect(noWorkbook?.entry.expectImportError).toBe(true);
    expect(noWorkbook?.result.ledger.totals).toMatchObject({ refused: 4, unaccounted: 0, mapped: 0, total: 4 });
    for (const o of run.fixtures) {
      expect({ id: o.entry.id, unaccounted: o.result.ledger.totals.unaccounted }).toEqual({ id: o.entry.id, unaccounted: 0 });
      if (o.entry.id !== 'edge-no-workbook') expect(o.result.ledger.totals.refused).toBeUndefined();
    }
  });

  it('builds a report whose scoreboard rows are the plan rows this run measures', () => {
    const report = toXlsxReport(run);
    expect(report.scoreboard.map((r) => r.id)).toEqual(['L4', 'L5', 'L6', 'L7', 'L8']);
    const l8 = report.scoreboard.find((r) => r.id === 'L8');
    // every part is met: no unaccounted part, a state word on every item, every construct found in a source is in its report, and every loss id that occurs in the inspect report or the import report of the corpus has evidence
    const covered = new Set([...CLAIMED_IDS, ...LOSS_TESTS.map((t) => t.id)]);
    const inspectIds = new Set(report.files.flatMap((f) => f.loss.map((i) => i.id)));
    const occurring = [...new Set([...inspectIds, ...report.files.flatMap((f) => (f.importLoss ?? []).map((i) => i.id))])].sort();
    expect(occurring.filter((id) => !covered.has(id))).toEqual([]);
    // the ids that only the import report tells are the ones the claims for it were made for
    expect(occurring.filter((id) => !inspectIds.has(id))).toEqual(['xlsx.hiddenSheets', 'xlsx.package.invalidParts', 'xlsx.package.keptAnchor']);
    expect(l8?.status).toBe('met');
    expect(l8?.measured).toContain(`every loss id that occurs on the corpus has evidence; evidence of the ${occurring.length} loss ids that occur on the corpus: ${occurring.filter((id) => CLAIMED_IDS.includes(id)).length} by a corpus claim (`);
    const items = report.files.reduce((n, f) => n + f.loss.length + (f.importLoss ?? []).length, 0);
    expect(l8?.measured).toContain(`and ${occurring.length} loss ids occur in the reports of the corpus (`);
    expect(l8?.measured).toContain(`${items} in all)`);
    expect(l8?.measured).toMatch(/(\d+) report items are checked only against a candidate in the package and not against an exact construct \(cf-hostile: xlsx\.conditionalFormatting, /);
    expect(l8?.measured).toContain('names-scopes: xlsx.formulas.cachedOnly');
    expect(l8?.measured).toContain('2 by a cited unit test (xlsx.images.svgOverBudget: packages/io/src/xlsx/loss.test.ts, "tells an SVG over the paint budget at the extent the file gives it once for its part, as xlsx.images.svgOverBudget, kept, and counts it as a picture that is not drawn (a small one, a hidden one and a part used twice are not told twice)"; xlsx.charts.overBudget: packages/io/src/xlsx/loss.test.ts, "tells a chart');
    expect(l8?.measured).toContain('0 by none');
    expect(l8?.measured).toMatch(/loss report states: (\d+) of \1 items start with their state word/);
    expect(l8?.measured).toMatch(/; (\d+) of \1 constructs found in the source packages of 63 files are in the loss report of their file with a state word the catalogue gives them \(0 missing from the report, 0 with another state, 0 items in a report with no such construct/);
    expect(l8?.measured).toContain('refused 4 parts in 1 file (edge-no-workbook, refused by design)');
    expect(report.files).toHaveLength(committed.length);
  });

  it('is deterministic: a second run of a file gives identical results', async () => {
    for (const id of [
      'cell-types',
      'formulas-modern',
      'openpyxl-image',
      'edge-duplicate-sheet-names',
    ]) {
      const entry = manifest.fixtures.find((f) => f.id === id);
      const bytes = new Uint8Array(
        readFileSync(path.join(XLSX_FIXTURES_DIR, entry?.filename ?? ''))
      );
      const a = await runXlsxFixture(sourceApi, bytes);
      const b = await runXlsxFixture(sourceApi, bytes);
      expect(b).toEqual(a);
    }
  });
});
