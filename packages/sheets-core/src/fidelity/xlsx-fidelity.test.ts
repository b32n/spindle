import path from 'node:path';
import { describeOutcome, runHarness } from '../../../../scripts/fidelity-core/harness';
import { XLSX_KINDS, runXlsxFixture } from '../../../../scripts/xlsx-fidelity/run';
import { LOSS_CLAIMS } from '../../../../scripts/xlsx-fidelity/loss-claims';
import { toXlsxReport } from '../../../../scripts/xlsx-fidelity/report';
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
    // two parts are met (no unaccounted part, a state word on every item) and the checked constructs are all in their reports, but loss ids occur on the corpus that no claim covers: not measured
    const claimed = new Set(LOSS_CLAIMS.flatMap((c) => c.ids));
    const gap = [...new Set(report.files.flatMap((f) => f.loss.map((i) => i.id)))].filter((id) => !claimed.has(id)).sort();
    const gapItems = report.files.flatMap((f) => f.loss).filter((i) => !claimed.has(i.id)).length;
    expect(gap.length).toBeGreaterThan(0);
    expect(l8?.status).toBe('not-measured');
    expect(l8?.measured).toContain(`${gap.length} loss ids occur on the corpus without a claim (${gapItems} of ${report.files.flatMap((f) => f.loss).length} report items): ${gap.join(', ')}`);
    expect(l8?.measured).toMatch(/loss report states: (\d+) of \1 items start with their state word/);
    expect(l8?.measured).toMatch(/\((\d+) of \1 constructs found in the source packages of 62 files are in the loss report of their file with a state word the catalogue gives them; 0 missing from the report, 0 with another state, 0 items in a report with no such construct/);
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
