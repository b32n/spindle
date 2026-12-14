/**
 * The PPTX adapter for the generic harness: one file in, four measurements out (model, loss, roundtrip, ledger). Every
 * step catches its own failures, so a throwing importer is a recorded result, never a crash.
 *
 * The reader (plan K9) and the writer (K12) exist: `model` holds the imported presentation (or the import
 * error, for the files that are not presentations) with the text parity check against the source, and `roundtrip` is import -> export -> import with the
 * writer's own report of what it does not export yet. Against an API without `importPptx` the model records `importError: "no importer"`.
 */
import path from 'node:path';
import { diffValues } from '../fidelity-core/diff';
import type { HarnessAdapter } from '../fidelity-core/harness';
import { readParts } from '../fidelity-core/ooxml-package';
import type { Json, LossSnapshot, RoundtripSnapshot } from '../fidelity-core/types';
import { NO_IMPORTER, type PptxEditorApi } from './api';
import { elementMapping, type ElementMapping } from './elements';
import { buildLedger, type LedgerSnapshot } from './ledger';
import { countPresentation, diffField, elementSignatures, normalizePresentation, positionTolerance, scrubMessage } from './normalize';
import { textParity, type TextParity } from './parity';

export const PPTX_KINDS = ['model', 'loss', 'roundtrip', 'ledger'] as const;
export type PptxKind = (typeof PPTX_KINDS)[number];

export interface ModelSnapshot {
  importError: string | null;
  warnings: string[];
  presentation: Json | null;
  /** Source text runs against the model's (plan K9): present when a model was produced. */
  textParity?: TextParity;
}

export interface PptxResult {
  loss: LossSnapshot;
  model: ModelSnapshot;
  roundtrip: RoundtripSnapshot;
  ledger: LedgerSnapshot;
  /** Source slide elements against the model's (launch row L13): measured on every run, not a snapshot kind, so it has no golden. */
  elementMapping: ElementMapping;
  /** The `code` of the error the import threw (not a snapshot kind: the accounting of a refusal by design reads it). */
  importErrorCode?: string;
}

/** Repository root and working directory, removed from error messages so the goldens do not depend on the checkout. */
const PATH_ROOTS = [path.resolve(__dirname, '..', '..'), process.cwd()];
const errorMessage = (e: unknown): string =>
  scrubMessage(e instanceof Error ? e.message : String(e), PATH_ROOTS);

const FORMAT = 'pptx';

async function inspect(api: PptxEditorApi, bytes: Uint8Array): Promise<LossSnapshot> {
  try {
    const report = await api.inspectPptx(bytes);
    return {
      format: report.format,
      items: [...report.items].sort((a, b) => a.id.localeCompare(b.id)),
    };
  } catch (e) {
    // detectPptxLoss is documented never to throw; if it does, that is a finding to record, not a crash.
    return {
      format: FORMAT,
      items: [
        {
          id: 'harness.inspectThrew',
          label: 'inspectPptx threw',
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

/**
 * What the round trip compares: the imported presentation without what is not content of the deck.
 * - `fonts` is derived from every typeface the package's XML names (`latin`, `ea`, `cs`), including markup the model does not carry
 *   (paragraph-end run properties, master and theme parts that nothing uses), so it is not a property of modelled content: the fonts of runs and of the theme
 *   are compared as part of the slides, layouts and theme.
 * - A slide with an `error` failed at import and holds no content; the writer writes it as an empty slide (the export warning says
 *   so), which reads back as an empty slide on a layout. Its `error`, `elements` and `layoutPart` are not compared.
 */
export function comparable(before: Json, after: Json): [Json, Json] {
  const left = structuredClone(before) as Record<string, unknown>;
  const right = structuredClone(after) as Record<string, unknown>;
  delete left.fonts;
  delete right.fonts;
  const [ls, rs] = [left.slides, right.slides];
  if (Array.isArray(ls) && Array.isArray(rs))
    ls.forEach((slide: Record<string, unknown>, i) => {
      if (slide.error === undefined || !rs[i]) return;
      for (const s of [slide, rs[i] as Record<string, unknown>]) for (const key of ['error', 'elements', 'layoutPart']) delete s[key];
    });
  return [left as Json, right as Json];
}

/** Import -> export -> import again, and the structured difference between the two imported models. */
async function roundtrip(
  api: PptxEditorApi,
  presentation: unknown,
  imported: Json
): Promise<RoundtripSnapshot> {
  if (!api.exportPptx || !api.importPptx) return roundtripOf('export-error', { error: 'no exporter' });
  let exported: { bytes: Uint8Array; warnings: string[] };
  try {
    exported = await api.exportPptx(presentation);
  } catch (e) {
    return roundtripOf('export-error', { error: errorMessage(e) });
  }
  try {
    const second = await api.importPptx(exported.bytes);
    return roundtripOf('ok', {
      exportWarnings: exported.warnings,
      reimportWarnings: second.warnings,
      diff: diffValues(...comparable(imported, normalizePresentation(second.presentation)), {
        counts: countPresentation,
        field: diffField,
        signatures: elementSignatures,
        tolerance: positionTolerance,
      }),
    });
  } catch (e) {
    return roundtripOf('reimport-error', { error: errorMessage(e), exportWarnings: exported.warnings });
  }
}

/** The `code` of an `ImportError`; none for any other error. */
const errorCode = (e: unknown): string | undefined =>
  typeof (e as { code?: unknown } | null)?.code === 'string' ? (e as { code: string }).code : undefined;

async function importModel(
  api: PptxEditorApi,
  bytes: Uint8Array
): Promise<{ model: ModelSnapshot; raw: unknown; code?: string }> {
  if (!api.importPptx)
    return { model: { importError: NO_IMPORTER, warnings: [], presentation: null }, raw: null };
  try {
    const { warnings, presentation } = await api.importPptx(bytes);
    return {
      model: { importError: null, warnings, presentation: normalizePresentation(presentation) },
      raw: presentation,
    };
  } catch (e) {
    return {
      model: { importError: errorMessage(e), warnings: [], presentation: null },
      raw: null,
      code: errorCode(e),
    };
  }
}

/** The package part names the importer stored in the opaque part store: every part reference of every opaque element, groups included. */
export function opaquePartNames(presentation: unknown): Set<string> {
  const names = new Set<string>();
  const walk = (elements: unknown): void => {
    if (!Array.isArray(elements)) return;
    for (const e of elements as Array<Record<string, unknown>>) {
      if (e.kind === 'opaque') {
        for (const p of e.parts as Array<{ partName?: string }>) if (p.partName) names.add(p.partName);
      } else if (e.kind === 'group') walk(e.children);
    }
  };
  for (const slide of ((presentation as { slides?: Array<{ elements?: unknown }> } | null)?.slides ?? [])) walk(slide.elements);
  return names;
}

/** Run one file through inspect -> import -> export -> re-import, plus the ledger. Never throws. */
export async function runPptxFixture(api: PptxEditorApi, bytes: Uint8Array, refusedByDesign = false): Promise<PptxResult> {
  const loss = await inspect(api, bytes);
  const { model, raw, code } = await importModel(api, bytes);
  const parts = await readParts(bytes);
  const opaque = opaquePartNames(raw);
  if (model.presentation !== null) model.textParity = textParity(parts, model.presentation);
  return {
    loss,
    model,
    ...(code === undefined ? {} : { importErrorCode: code }),
    roundtrip:
      model.presentation === null
        ? roundtripOf('skipped-import-error')
        : await roundtrip(api, raw, model.presentation),
    ledger: buildLedger({
      parts,
      lossIds: loss.items.map((i) => i.id),
      importFailed: model.importError !== null,
      refusedByDesign,
      isOpaque: (name) => opaque.has(name),
    }),
    elementMapping: elementMapping(parts, model.presentation),
  };
}

/** The result of a run that did not finish (timed out): every kind says so. */
export function crashedResult(message: string): PptxResult {
  const scrubbed = scrubMessage(message, PATH_ROOTS);
  return {
    loss: {
      format: FORMAT,
      items: [
        {
          id: 'harness.crashed',
          label: 'the harness run did not finish',
          count: 1,
          effect: scrubbed,
        },
      ],
    },
    model: { importError: scrubbed, warnings: [], presentation: null },
    roundtrip: roundtripOf('skipped-import-error'),
    ledger: {
      package: 'unreadable',
      importError: true,
      totals: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, total: 0 },
      parts: [],
    },
    elementMapping: { source: 0, editable: 0, opaque: 0, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } },
  };
}

export function pptxAdapter(api: PptxEditorApi): HarnessAdapter<PptxResult> {
  return {
    kinds: PPTX_KINDS,
    run: (bytes, entry) => runPptxFixture(api, bytes, entry.expectImportError === true),
    crashed: crashedResult,
    snapshot: (result, kind) => result[kind as PptxKind],
    importError: (result) => result.model.importError,
  };
}
