import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import * as io from '@b32nio/spindle-io/xlsx';
import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx } from './xlsx';
import { importWorkerHooks } from './xlsx-import-worker';

// The editor's open in a worker (the scan in the worker, the file moved to it, the result slim, the model built in slices of every check and swapped in) against the open on the calling thread, for every
// file of the corpus, the e2e files and the oracle files: the same loss report, the same warnings, and the same workbook, which is compared by what the workbook writes (a file with the same bytes: the
// ids of the rows and columns are made up on load, so the model itself is not comparable key for key; the export is deterministic and holds every cell, style, size, rule, name, note and kept part).

const ROOT = resolve(__dirname, '../../../..');
const DIRS = ['fixtures/xlsx', 'e2e/fixtures', 'packages/io/src/xlsx/oracle'];
const FILES = DIRS.flatMap((dir) =>
  readdirSync(resolve(ROOT, dir))
    .filter((name) => name.endsWith('.xlsx'))
    .map((name) => [`${dir}/${name}`, resolve(ROOT, dir, name)] as const)
);

const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

async function opened(file: string, worker: boolean): Promise<{ loss: unknown; warnings: string[]; written: string } | { error: string }> {
  const wb = new WorkbookImpl('w', 'W');
  const bytes = new Uint8Array(readFileSync(file));
  try {
    const { loss, warnings } = await importFromXlsx(bytes, wb, worker ? { createWorker: () => channelWorker((port) => io.serveImport(port, importWorkerHooks(io))), transferBytes: true, sliceMs: 0 } : { sliceMs: 0 });
    return { loss, warnings, written: sha(await exportToXlsx(wb)) };
  } catch (e) {
    return { error: `${(e as { code?: string }).code} ${(e as Error).message}` };
  }
}

describe('the open in a worker gives the open on the calling thread', () => {
  it('has a corpus to compare over', () => {
    expect(FILES.length).toBeGreaterThanOrEqual(60);
  });

  it.each(FILES)('%s', async (_name, file) => {
    const here = await opened(file, false);
    const there = await opened(file, true);
    expect(there).toEqual(here);
  });
});
