import JSZip from 'jszip';
import {
  crashedResult,
  runXlsxFixture,
  xlsxAdapter,
  XLSX_KINDS,
} from '../../../../scripts/xlsx-fidelity/run';
import type { WorkbookLike, XlsxEditorApi } from '../../../../scripts/xlsx-fidelity/api';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx } from '../export/xlsx';
import { sourceApi } from './support';

const emptyData = {
  id: 'w',
  name: 'n',
  activeSheetId: 's',
  defaultRowHeight: 20,
  defaultColWidth: 100,
  stylePool: {},
  formatPool: {},
  sheets: [{ id: 's', name: 'S', rowCount: 1, colCount: 1, cells: [], config: {} }],
};
const fakeWorkbook = (): WorkbookLike => ({ getData: () => emptyData });
const okLoss = {
  format: 'xlsx',
  items: [
    { id: 'xlsx.b', label: 'B', count: 1, effect: 'e' },
    { id: 'xlsx.a', label: 'A', count: 2, effect: 'e' },
  ],
};
const api = (over: Partial<XlsxEditorApi> = {}): XlsxEditorApi => ({
  createWorkbook: fakeWorkbook,
  importFromXlsx: async () => ({ warnings: ['w'], loss: okLoss }),
  exportToXlsx: async () => new Uint8Array([1]),
  inspectXlsx: async () => okLoss,
  functionNames: () => new Set(['SUM']),
  ...over,
});
const bytes = new Uint8Array([1, 2, 3]);

async function sampleWorkbook(): Promise<Uint8Array> {
  const wb = new WorkbookImpl('id', 'name');
  wb.setCellValue(undefined, 0, 0, 5);
  wb.setCellValue(undefined, 1, 0, 'text');
  wb.setFormula(undefined, 2, 0, '=A1*2');
  return exportToXlsx(wb);
}

describe('runXlsxFixture with the real engine', () => {
  it('imports, round-trips, builds the ledger and compares values for a valid workbook', async () => {
    const result = await runXlsxFixture(sourceApi, await sampleWorkbook());
    expect(result.model.importError).toBeNull();
    expect(result.model.workbook).toMatchObject({
      sheets: [
        { cells: { A1: { value: 5 }, A2: { value: 'text' }, A3: { value: 10, formula: '=A1*2' } } },
      ],
    });
    expect(result.roundtrip.status).toBe('ok');
    expect(result.roundtrip.diff?.total).toBe(0);
    expect(result.ledger.package).toBe('zip');
    expect(result.ledger.importError).toBe(false);
    expect(result.ledger.totals.total).toBeGreaterThan(3);
    expect(result.values).toMatchObject({
      status: 'ok',
      formulaCells: 1,
      compared: 1,
      matched: 1,
      mismatched: 0,
    });
    expect(result.loss).toEqual({ format: 'xlsx', items: [] });
  });

  it('records an import error for bytes that are not a package instead of crashing', async () => {
    const result = await runXlsxFixture(sourceApi, new Uint8Array([9, 9, 9]));
    expect(result.model.importError).toEqual(expect.any(String));
    expect(result.model.workbook).toBeNull();
    expect(result.roundtrip.status).toBe('skipped-import-error');
    expect(result.ledger).toMatchObject({ package: 'unreadable', importError: true });
    expect(result.values.status).toBe('unreadable-package');
  });

  it('knows an OLE compound file when it sees one', async () => {
    const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]);
    const result = await runXlsxFixture(sourceApi, ole);
    expect(result.ledger.package).toBe('ole');
    expect(result.values.status).toBe('unreadable-package');
    expect(result.model.importError).toEqual(expect.any(String));
  });

  it('gives a zip that has no workbook an import error but still a ledger and values status', async () => {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types/>');
    zip.file('docProps/app.xml', '<a/>');
    const result = await runXlsxFixture(sourceApi, await zip.generateAsync({ type: 'uint8array' }));
    expect(result.model.importError).toEqual(expect.any(String));
    expect(result.ledger.package).toBe('zip');
    expect(result.ledger.totals).toMatchObject({ total: 2, unaccounted: 2, mapped: 0 });
    expect(result.values).toMatchObject({ status: 'skipped-import-error', formulaCells: 0 });
  });
});

describe('runXlsxFixture and the refusal the manifest expects', () => {
  const noWorkbook = async () => {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types/>');
    zip.file('docProps/app.xml', '<a/>');
    return zip.generateAsync({ type: 'uint8array' });
  };

  it('counts the parts of a refused package as refused when the manifest expects the error', async () => {
    const result = await runXlsxFixture(sourceApi, await noWorkbook(), true);
    expect(result.model.importError).toEqual(expect.any(String));
    expect(result.ledger.totals).toEqual({ mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 2, total: 2 });
  });

  it('keeps the parts unaccounted for a file that fails without being expected to', async () => {
    const result = await runXlsxFixture(sourceApi, await noWorkbook());
    expect(result.ledger.totals).toMatchObject({ unaccounted: 2, total: 2 });
    expect(result.ledger.totals.refused).toBeUndefined();
  });

  it('gives the adapter the manifest entry: only a file that expects the error is refused', async () => {
    const adapter = xlsxAdapter(sourceApi);
    const entry = (expectImportError?: boolean) =>
      ({ id: 'x', filename: 'x.xlsx', title: 't', source: { tool: 't', os: 'o' }, license: 'l', constructs: [], notes: '', expectImportError }) as Parameters<typeof adapter.run>[1];
    const expected = await adapter.run(await noWorkbook(), entry(true));
    const other = await adapter.run(await noWorkbook(), entry(false));
    const unset = await adapter.run(await noWorkbook(), entry());
    expect(expected.ledger.totals).toMatchObject({ refused: 2, unaccounted: 0 });
    expect(other.ledger.totals).toMatchObject({ unaccounted: 2 });
    expect(unset.ledger.totals).toMatchObject({ unaccounted: 2 });
  });

  it('does not refuse anything in a file that imports, even when the manifest expects an error', async () => {
    const result = await runXlsxFixture(sourceApi, await sampleWorkbook(), true);
    expect(result.model.importError).toBeNull();
    expect(result.ledger.totals.refused).toBeUndefined();
    expect(result.ledger.totals.unaccounted).toBe(0);
  });
});

describe('runXlsxFixture with a scripted API', () => {
  it('sorts the loss items and keeps the warnings', async () => {
    const result = await runXlsxFixture(api(), bytes);
    expect(result.loss.items.map((i) => i.id)).toEqual(['xlsx.a', 'xlsx.b']);
    expect(result.model.warnings).toEqual(['w']);
    expect(result.roundtrip.status).toBe('ok');
  });

  it('records a throwing inspector as a finding', async () => {
    const result = await runXlsxFixture(
      api({ inspectXlsx: () => Promise.reject(new Error('inspect broke')) }),
      bytes
    );
    expect(result.loss).toEqual({
      format: 'xlsx',
      items: [
        {
          id: 'harness.inspectThrew',
          label: 'inspectXlsx threw',
          count: 1,
          effect: 'inspect broke',
        },
      ],
    });
    const stringy = await runXlsxFixture(
      api({ inspectXlsx: () => Promise.reject('plain') }),
      bytes
    );
    expect(stringy.loss.items[0].effect).toBe('plain');
  });

  it('records import, export and re-import failures at the right level', async () => {
    const imp = await runXlsxFixture(
      api({ importFromXlsx: () => Promise.reject(new Error('import broke')) }),
      bytes
    );
    expect(imp.model).toEqual({ importError: 'import broke', warnings: [], workbook: null });
    expect(imp.roundtrip.status).toBe('skipped-import-error');

    const exp = await runXlsxFixture(
      api({ exportToXlsx: () => Promise.reject(new Error('export broke')) }),
      bytes
    );
    expect(exp.roundtrip).toEqual({
      status: 'export-error',
      error: 'export broke',
      exportWarnings: [],
      reimportWarnings: [],
      diff: null,
    });

    let calls = 0;
    const re = await runXlsxFixture(
      api({
        importFromXlsx: async () =>
          ++calls === 1
            ? { warnings: [], loss: okLoss }
            : Promise.reject(new Error('second import broke')),
      }),
      bytes
    );
    expect(re.roundtrip).toMatchObject({ status: 'reimport-error', error: 'second import broke' });
  });

  it('keeps the loss report the import returns, checks it as well as the inspect report, and has none when the import throws', async () => {
    const importLoss = { format: 'xlsx', items: [{ id: 'xlsx.hiddenSheets', label: 'H', count: 1, effect: 'approximated: x' }] };
    const told = await runXlsxFixture(api({ importFromXlsx: async () => ({ warnings: [], loss: importLoss }) }), bytes);
    expect(told.importLoss).toEqual(importLoss.items);
    expect(told.loss.items.map((i) => i.id)).toEqual(['xlsx.a', 'xlsx.b']);
    // the package is no zip, so the claim for the item finds no construct: a phantom, in the import report's check and not the inspect report's
    expect(told.importLossCheck.findings.map((f) => f.id)).toEqual(['xlsx.hiddenSheets']);
    expect(told.lossCheck.findings).toEqual([]);
    const broke = await runXlsxFixture(api({ importFromXlsx: () => Promise.reject(new Error('no')) }), bytes);
    expect(broke.importLoss).toEqual([]);
  });

  it('carries re-import warnings and an empty diff when the second import matches', async () => {
    let calls = 0;
    const result = await runXlsxFixture(
      api({ importFromXlsx: async () => ({ warnings: [`call ${++calls}`], loss: okLoss }) }),
      bytes
    );
    expect(result.roundtrip).toMatchObject({ status: 'ok', reimportWarnings: ['call 2'] });
    expect(result.roundtrip.diff?.total).toBe(0);
  });

  it('carries the warnings the export gave, also when the export or the second import then fails (the real export names a thread it writes as a note)', async () => {
    const warns = (...messages: string[]) => async (_wb: WorkbookLike, options?: { onWarning?: (m: string) => void }) => {
      messages.forEach((m) => options?.onWarning?.(m));
      return new Uint8Array([1]);
    };
    const ok = await runXlsxFixture(api({ exportToXlsx: warns('a thread became a note', 'another') }), bytes);
    expect(ok.roundtrip).toMatchObject({ status: 'ok', exportWarnings: ['a thread became a note', 'another'] });
    const crash = async (_wb: WorkbookLike, options?: { onWarning?: (m: string) => void }) => {
      options?.onWarning?.('before the failure');
      throw new Error('export broke');
    };
    const failed = await runXlsxFixture(api({ exportToXlsx: crash }), bytes);
    expect(failed.roundtrip).toMatchObject({ status: 'export-error', exportWarnings: ['before the failure'] });
    let calls = 0;
    const second = await runXlsxFixture(
      api({
        exportToXlsx: warns('kept'),
        importFromXlsx: async () => (++calls === 1 ? { warnings: [], loss: okLoss } : Promise.reject(new Error('second import broke'))),
      }),
      bytes
    );
    expect(second.roundtrip).toMatchObject({ status: 'reimport-error', exportWarnings: ['kept'] });
    // the adapter over the real core passes the option on
    const real = new WorkbookImpl('w', 'W');
    // (two threads on one cell are written as one note, which the export tells)
    const anchor = { rowId: real.getSheet().ensureRowId(0), colId: real.getSheet().ensureColId(0) };
    real.getSheet().comments.addImported([
      { id: 't1', status: 'open', createdAt: '2026-01-01T00:00:00.000Z', anchor, comments: [{ id: 'c1', authorId: 'a', authorName: 'A', body: 'q', createdAt: '2026-01-01T00:00:00.000Z', mentions: [] }] } as never,
      { id: 't2', status: 'open', createdAt: '2026-01-02T00:00:00.000Z', anchor, comments: [{ id: 'c2', authorId: 'b', authorName: 'B', body: 'a', createdAt: '2026-01-02T00:00:00.000Z', mentions: [] }] } as never,
    ]);
    const via: string[] = [];
    await sourceApi.exportToXlsx(real, { onWarning: (m) => via.push(m) });
    expect(via).toHaveLength(1);
    expect(via[0]).toMatch(/2 comment thread\(s\) were saved as notes/);
  });

  it('removes the checkout path from error messages', async () => {
    const result = await runXlsxFixture(
      api({
        importFromXlsx: () => Promise.reject(new Error(`cannot open ${process.cwd()}/x.xlsx`)),
      }),
      bytes
    );
    expect(result.model.importError).toBe('cannot open <repo>/x.xlsx');
  });
});

describe('crashed results and the adapter', () => {
  it('says every kind did not finish', () => {
    const r = crashedResult(`timed out in ${process.cwd()}`);
    expect(r.model).toEqual({ importError: 'timed out in <repo>', warnings: [], workbook: null });
    expect(r.loss.items[0]).toMatchObject({ id: 'harness.crashed', effect: 'timed out in <repo>' });
    expect(r.roundtrip.status).toBe('skipped-import-error');
    expect(r.ledger.package).toBe('unreadable');
    expect(r.values.status).toBe('unreadable-package');
  });

  it('exposes the five kinds and maps results onto the harness contract', async () => {
    const adapter = xlsxAdapter(api());
    expect(adapter.kinds).toEqual(XLSX_KINDS);
    expect(XLSX_KINDS).toEqual(['model', 'loss', 'roundtrip', 'ledger', 'values']);
    const result = await adapter.run(bytes, {} as never);
    for (const kind of XLSX_KINDS) expect(adapter.snapshot(result, kind)).toBe(result[kind]);
    expect(adapter.importError(result)).toBeNull();
    expect(adapter.importError(adapter.crashed('x'))).toBe('x');
  });
});
