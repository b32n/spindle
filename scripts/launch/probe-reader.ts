/**
 * The XLSX reader (`importXlsx`) as the reader-budget probes run it: the limits are the reader's own, so what the probes judge is what the
 * reader keeps and reports, not what the editor builds from it (which holds a second copy of every cell and is outside these budgets).
 * What it hands the judge: the cuts the reader reported, and counts of what its result holds.
 */
import type { ImportOutcome, Importer } from './safety';

/** The part of the reader's result the probes count. */
export interface ReaderResult {
  sheets: Array<{
    cells: Map<string, unknown>;
    threads?: Array<{ comments: Array<{ text: string }> }>;
    opaque?: { objects?: Array<{ image?: { shown: boolean } }> };
  }>;
  limitLoss?: Array<{ label: string; count?: number }>;
  opaqueParts?: Array<{ bytes: Uint8Array }>;
}

const sum = <T>(items: T[], size: (item: T) => number): number => items.reduce((n, item) => n + size(item), 0);

/** What a reader's result is reduced to for the judge: no model (a result of millions of cells has none that can be written as text), the cuts and the counts. */
export function summarize(result: ReaderResult): ImportOutcome {
  const threads = result.sheets.flatMap((s) => s.threads ?? []);
  const objects = result.sheets.flatMap((s) => s.opaque?.objects ?? []);
  const parts = result.opaqueParts ?? [];
  return {
    model: '',
    cuts: (result.limitLoss ?? []).map((item) => ({ label: item.label, count: item.count ?? 1 })),
    kept: {
      cells: sum(result.sheets, (s) => s.cells.size),
      sheets: result.sheets.length,
      comments: sum(threads, (t) => t.comments.length),
      commentChars: sum(threads, (t) => sum(t.comments, (c) => c.text.length)),
      objects: objects.length,
      images: objects.filter((o) => o.image?.shown === true).length,
      opaqueParts: parts.length,
      opaqueBytes: sum(parts, (p) => p.bytes.length),
      opaquePartBytes: Math.max(0, ...parts.map((p) => p.bytes.length)),
    },
  };
}

/** The reader over the built package, with the shipped limits (no option given). */
export async function builtReader(): Promise<Importer> {
  const { importXlsx } = (await import('@b32nio/spindle-io/xlsx')) as unknown as { importXlsx(bytes: Uint8Array): Promise<ReaderResult> };
  return async (bytes) => summarize(await importXlsx(bytes));
}
