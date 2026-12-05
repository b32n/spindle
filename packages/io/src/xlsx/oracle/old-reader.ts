import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import type { SpreadsheetImportResult } from '@b32nio/spindle-shared/export/xlsx';

// ---------------------------------------------------------------------------
// What the `exceljs` reader (4.4.0, removed in S14) gave for a package, from the frozen oracle (see README.md in this folder). The key of a
// package is the hash of its parts' names and contents (not of the zip's bytes, which carry the time the zip was made), so a test that
// builds its package in memory finds its entry whenever it builds the same parts. A package that has no entry is a package the oracle
// was not taken for: the call fails, and the new entry cannot be made (the reader it comes from is gone).
// ---------------------------------------------------------------------------

type Revive = (v: unknown) => unknown;
const revive: Revive = (v) => {
  if (Array.isArray(v)) return v.map(revive);
  if (v !== null && typeof v === 'object') {
    const o = v as Record<string, unknown>;
    if ('$map' in o) return new Map((o.$map as Array<[unknown, unknown]>).map(([k, x]) => [revive(k), revive(x)]));
    if ('$set' in o) return new Set((o.$set as unknown[]).map(revive));
    return Object.fromEntries(Object.entries(o).map(([k, x]) => [k, revive(x)]));
  }
  return v;
};

interface Entry {
  label: string;
  result?: unknown;
  /** The code of the `ImportError` the old reader threw. */
  error?: string;
}

let table: Record<string, Entry> | undefined;
const entries = (): Record<string, Entry> => (table ??= JSON.parse(readFileSync(resolve(__dirname, 'exceljs-reader-4.4.0.json'), 'utf8')) as Record<string, Entry>);

/** The hash of a package by what is in it (a part's name and bytes), whatever the order, compression and dates of the zip. */
export async function packageKey(bytes: Uint8Array): Promise<string> {
  const zip = await JSZip.loadAsync(bytes);
  const hash = createHash('sha256');
  for (const name of Object.keys(zip.files).filter((n) => !zip.files[n].dir).sort()) {
    hash.update(`${name}\0`);
    hash.update(await zip.files[name].async('uint8array'));
    hash.update('\0');
  }
  return hash.digest('hex');
}

/** The result the old reader gave for `bytes`, or its `ImportError` code as `{ code }` thrown. A package that cannot be opened as a zip is keyed by its own bytes. */
export async function oldReader(bytes: Uint8Array): Promise<SpreadsheetImportResult> {
  const key = await packageKey(bytes).catch(() => createHash('sha256').update(bytes).digest('hex'));
  const entry = entries()[key];
  if (entry === undefined) throw new Error(`the frozen oracle has no entry for this package (${key}): it was not one of the packages the old reader was run on`);
  if (entry.error !== undefined) throw Object.assign(new Error(`the old reader refused it: ${entry.error}`), { code: entry.error });
  return revive(entry.result) as SpreadsheetImportResult;
}
