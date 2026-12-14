/**
 * The XLSX adapter for the generic harness: one file in, five measurements out (model, loss, roundtrip, ledger,
 * values). Every step catches its own failures, so a throwing importer is a recorded result, never a crash.
 */
import path from 'node:path';
import { diffValues } from '../fidelity-core/diff';
import type { HarnessAdapter } from '../fidelity-core/harness';
import { readParts } from '../fidelity-core/ooxml-package';
import type { Json, LossItem, LossSnapshot, RoundtripSnapshot } from '../fidelity-core/types';
import type { WorkbookLike, XlsxEditorApi } from './api';
import { lossChecks, type LossCheck } from './loss-claims';
import { buildLedger, notesDrawings, unreferencedComments, type LedgerSnapshot } from './ledger';
import {
  countWorkbook,
  diffField,
  normalizeWorkbook,
  opaquePartNames,
  resolvePools,
  scrubMessage,
} from './normalize';
import { compareValues, readFileFormulas, unreadableValues, type ValuesSnapshot } from './values';

export const XLSX_KINDS = ['model', 'loss', 'roundtrip', 'ledger', 'values'] as const;
export type XlsxKind = (typeof XLSX_KINDS)[number];

export interface ModelSnapshot {
  importError: string | null;
  warnings: string[];
  workbook: Json | null;
}

export interface XlsxResult {
  loss: LossSnapshot;
  model: ModelSnapshot;
  roundtrip: RoundtripSnapshot;
  ledger: LedgerSnapshot;
  values: ValuesSnapshot;
  /** The constructs of the source package against the loss report (launch row L8): measured on every run, not a snapshot kind, so it has no golden. */
  lossCheck: LossCheck;
  /** The items of the loss report the import returns (the first import of the run: the detector's items and the ones only the import tells), not a snapshot kind. */
  importLoss: LossItem[];
  /** The constructs of the source package against the import report: the claims made for what only the import tells both ways, the others for the items it has. */
  importLossCheck: LossCheck;
  /** The `code` of the error the import threw (not a snapshot kind: the accounting of a refusal by design reads it). */
  importErrorCode?: string;
}

/** Repository root and working directory, removed from error messages so the goldens do not depend on the checkout. */
const PATH_ROOTS = [path.resolve(__dirname, '..', '..'), process.cwd()];
const errorMessage = (e: unknown): string =>
  scrubMessage(e instanceof Error ? e.message : String(e), PATH_ROOTS);

/** The `code` of an `ImportError`; none for any other error. */
const errorCode = (e: unknown): string | undefined =>
  typeof (e as { code?: unknown } | null)?.code === 'string' ? (e as { code: string }).code : undefined;

const FORMAT = 'xlsx';

async function inspect(api: XlsxEditorApi, bytes: Uint8Array): Promise<LossSnapshot> {
  try {
    const report = await api.inspectXlsx(bytes);
    return {
      format: report.format,
      items: [...report.items].sort((a, b) => a.id.localeCompare(b.id)),
    };
  } catch (e) {
    // inspectXlsx is documented never to throw; if it does, that is a finding to record, not a crash.
    return {
      format: FORMAT,
      items: [
        {
          id: 'harness.inspectThrew',
          label: 'inspectXlsx threw',
          count: 1,
          effect: errorMessage(e),
        },
      ],
    };
  }
}

const roundtripOf = (
  status: RoundtripSnapshot['status'],
  extra: Partial<RoundtripSnapshot> = {}
): RoundtripSnapshot => ({
  status,
  exportWarnings: [],
  reimportWarnings: [],
  diff: null,
  ...extra,
});

/** Import -> export -> import again, and the structured difference between the two imported models. */
async function roundtrip(
  api: XlsxEditorApi,
  workbook: WorkbookLike,
  imported: Json
): Promise<RoundtripSnapshot> {
  let exported: Uint8Array;
  // what the export says it could not write (a thread with replies written as a note, ...): pinned in the golden with the rest of the round trip
  const exportWarnings: string[] = [];
  try {
    exported = await api.exportToXlsx(workbook, { onWarning: (message) => exportWarnings.push(message) });
  } catch (e) {
    return roundtripOf('export-error', { error: errorMessage(e), exportWarnings });
  }
  const second = api.createWorkbook();
  try {
    const { warnings } = await api.importFromXlsx(exported, second);
    return roundtripOf('ok', {
      exportWarnings,
      reimportWarnings: warnings,
      diff: diffValues(imported, normalizeWorkbook(second.getData()), {
        counts: countWorkbook,
        prepare: resolvePools,
        field: diffField,
      }),
    });
  } catch (e) {
    return roundtripOf('reimport-error', { error: errorMessage(e), exportWarnings });
  }
}

/** The normalised model of an import that recalculates on load; null when that import fails (the values step then reports it as skipped). */
async function recalculatedModel(api: XlsxEditorApi, bytes: Uint8Array): Promise<Json | null> {
  try {
    const workbook = api.createWorkbook();
    await api.importFromXlsx(bytes, workbook, { recalculateOnLoad: true });
    return normalizeWorkbook(workbook.getData());
  } catch {
    return null;
  }
}

/** Run one file through inspect -> import -> export -> re-import, plus the ledger and the values comparison. Never throws. */
export async function runXlsxFixture(api: XlsxEditorApi, bytes: Uint8Array, refusedByDesign = false): Promise<XlsxResult> {
  const loss = await inspect(api, bytes);

  const workbook = api.createWorkbook();
  let model: ModelSnapshot;
  let importLoss: LossItem[] = [];
  let importErrorCode: string | undefined;
  try {
    const { warnings, loss: told } = await api.importFromXlsx(bytes, workbook);
    importLoss = told.items;
    model = { importError: null, warnings, workbook: normalizeWorkbook(workbook.getData()) };
  } catch (e) {
    model = { importError: errorMessage(e), warnings: [], workbook: null };
    importErrorCode = errorCode(e);
  }

  const parts = await readParts(bytes);
  const importFailed = model.importError !== null;
  const roundtripResult =
    model.workbook === null ? roundtripOf('skipped-import-error') : await roundtrip(api, workbook, model.workbook);
  // The values comparison measures the engine against the file's saved results, so it imports with every formula the engine
  // can evaluate recalculated (the default import keeps the saved results, which would compare them with themselves).
  const recalculated = importFailed ? null : await recalculatedModel(api, bytes);
  return {
    loss,
    model,
    ...(importErrorCode === undefined ? {} : { importErrorCode }),
    roundtrip: roundtripResult,
    ledger: buildLedger({
      parts,
      lossIds: loss.items.map((i) => i.id),
      importFailed,
      refusedByDesign,
      unreferenced: unreferencedComments(parts),
      notesDrawings: notesDrawings(parts),
      // the parts the workbook keeps as written (S15)
      isOpaque: ((names) => (name: string) => names.has(name))(opaquePartNames(importFailed ? undefined : workbook.getData())),
    }),
    values:
      parts.kind === 'zip'
        ? compareValues(readFileFormulas(parts), recalculated, importFailed)
        : unreadableValues(),
    ...((checks) => ({ lossCheck: checks.inspect, importLoss, importLossCheck: checks.import }))(lossChecks(parts, loss.items, importLoss, { functions: api.functionNames() })),
  };
}

/** The result of a run that did not finish (timed out): every kind says so. */
export function crashedResult(message: string): XlsxResult {
  return {
    loss: {
      format: FORMAT,
      items: [
        {
          id: 'harness.crashed',
          label: 'the harness run did not finish',
          count: 1,
          effect: scrubMessage(message, PATH_ROOTS),
        },
      ],
    },
    model: { importError: scrubMessage(message, PATH_ROOTS), warnings: [], workbook: null },
    roundtrip: roundtripOf('skipped-import-error'),
    ledger: {
      package: 'unreadable',
      importError: true,
      totals: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, total: 0 },
      parts: [],
    },
    values: unreadableValues(),
    lossCheck: { checked: 0, reported: 0, candidateOnly: [], findings: [] },
    importLoss: [],
    importLossCheck: { checked: 0, reported: 0, candidateOnly: [], findings: [] },
  };
}

export function xlsxAdapter(api: XlsxEditorApi): HarnessAdapter<XlsxResult> {
  return {
    kinds: XLSX_KINDS,
    run: (bytes, entry) => runXlsxFixture(api, bytes, entry.expectImportError === true),
    crashed: crashedResult,
    snapshot: (result, kind) => result[kind as XlsxKind],
    importError: (result) => result.model.importError,
  };
}
