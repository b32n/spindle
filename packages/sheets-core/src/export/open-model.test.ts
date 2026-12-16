import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import * as io from '@b32nio/spindle-io/xlsx';
import { CASES, CASE_NAMES } from '../../../io/src/xlsx/worker/stream-cases';
import { book, randomBook } from '../../../io/src/xlsx/worker/stream-support';
import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import { outcome } from '../../../io/src/xlsx/worker/probes/diff-logic';
import { canonicalText } from '../../../io/src/xlsx/worker/test-support';
import { modelDigest } from '../test-support/model-digest';
import { SHAPES, styledBook } from '../test-support/open-shapes';
import { WorkbookImpl } from '../workbook';
import { exportToXlsx, importFromXlsx, type ImportFromXlsxOptions } from './xlsx';
import { importWorkerHooks } from './xlsx-import-worker';

// ---------------------------------------------------------------------------
// The model the editor's open builds, in the worker and on the calling thread, against the digests of the model master built (`open-model-oracle.json`, recorded with `RECORD_OPEN_ORACLE=1` before the
// model was built as the chunks arrive). Every package of the streaming differential (the named shapes and the random packages of `stream-differential.test.ts`), the corpus and the shapes of `open-shapes.ts`
// is opened on the calling thread and through the worker in chunks of different sizes: the digest of the whole model (`getData()` with the made-up ids replaced by the row, column and sheet they stand for:
// every cell with the order of its properties, the order of the cells, the order maps, the sheets' settings, the pools with their ids), of what the open reports (warnings and loss) and of the file the
// workbook writes must be one, and the recorded one.
// ---------------------------------------------------------------------------

const ORACLE_FILE = resolve(__dirname, 'open-model-oracle.json');
const RECORD = process.env.RECORD_OPEN_ORACLE === '1';
const oracle: Record<string, string> = RECORD ? {} : JSON.parse(readFileSync(ORACLE_FILE, 'utf8'));

const ROOT = resolve(__dirname, '../../../..');
// (the extensions the fidelity harness reads: its 63 committed files are the 63 of `fixtures/xlsx`; the other three of its manifest are made at run time: the zip bomb and the huge dimension are refused, the 1,000,000-cell file is the bench's)
const DIRS = ['fixtures/xlsx', 'e2e/fixtures', 'packages/io/src/xlsx/oracle'];
const FILES = DIRS.flatMap((dir) =>
  readdirSync(resolve(ROOT, dir))
    .filter((name) => /\.(xlsx|xlsm|xls)$/.test(name))
    .map((name) => [`${dir}/${name}`, resolve(ROOT, dir, name)] as const)
);

const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

type Options = ImportFromXlsxOptions & { chunkCells?: number; credit?: number };

/** What the open of `bytes` leaves: one digest of the model, the warnings, the loss and the file written back, or the refusal. */
async function opened(bytes: Uint8Array, options: Options, worker: boolean): Promise<string> {
  const wb = new WorkbookImpl('w', 'W');
  try {
    const { loss, warnings } = await importFromXlsx(bytes.slice(), wb, {
      ...options,
      sliceMs: 0,
      ...(worker ? { createWorker: () => channelWorker((port) => io.serveImport(port, importWorkerHooks(io))), transferBytes: true } : {}),
    });
    const report = createHash('sha256').update(canonicalText({ loss, warnings })).digest('hex');
    return `ok ${modelDigest(wb)} ${report} ${sha(await exportToXlsx(wb))}`;
  } catch (e) {
    return `error ${(e as { code?: string }).code} ${(e as Error).message}`;
  }
}

/** The calling thread's open against the recorded one, then the worker's in each of `chunks`. */
async function agrees(name: string, bytes: Uint8Array, options: Options, chunks: Array<number | undefined>): Promise<void> {
  const here = await opened(bytes, options, false);
  if (RECORD) oracle[name] = here;
  else expect(here).toBe(oracle[name]);
  for (const chunkCells of chunks) {
    for (const credit of [1, undefined]) {
      const there = await opened(bytes, { ...options, chunkCells, credit }, true);
      expect({ chunkCells, credit, there }).toEqual({ chunkCells, credit, there: here });
    }
  }
}

describe('the model of the open in a worker is the model master built', () => {
  afterAll(() => {
    if (RECORD) writeFileSync(ORACLE_FILE, `${JSON.stringify(oracle, null, 1)}\n`);
  });

  it('has the shapes the model has to get right', () => {
    expect(CASE_NAMES.length).toBeGreaterThanOrEqual(55);
    expect(Object.keys(SHAPES).length).toBeGreaterThanOrEqual(10);
    expect(FILES.length).toBeGreaterThanOrEqual(68);
  });

  describe('the named packages of the streaming differential', () => {
    // (the copy of the shapes here is the one `stream-differential.test.ts` has: each reads as the digest master's reader recorded)
    const readerOracle: Record<string, string> = JSON.parse(readFileSync(resolve(__dirname, '../../../io/src/xlsx/worker/stream-oracle.json'), 'utf8'));
    it.each(CASE_NAMES)('is the package of the streaming differential: %s', async (name) => {
      const bytes = await book(CASES[name].spec);
      expect(await outcome(() => io.importXlsx(bytes, CASES[name].options))).toBe(readerOracle[name]);
    });

    it.each(CASE_NAMES)('%s', async (name) => {
      const bytes = await book(CASES[name].spec);
      await agrees(`case ${name}`, bytes, CASES[name].options ?? {}, [1, 4, undefined]);
    }, 60_000);
  });

  describe('the random packages', () => {
    const SEEDS = Array.from({ length: 150 }, (_, i) => i);
    it.each(SEEDS)('seed %i', async (seed) => {
      const { bytes, options } = await randomBook(seed);
      await agrees(`seed ${seed}`, bytes, options, [3, undefined]);
    }, 60_000);
  });

  describe('the shapes of the model', () => {
    it.each(Object.keys(SHAPES))('%s', async (name) => {
      const bytes = await styledBook(SHAPES[name].book);
      await agrees(`shape ${name}`, bytes, SHAPES[name].options ?? {}, [1, 3, 4, undefined]);
    }, 60_000);
  });

  describe('the corpus', () => {
    it.each(FILES)('%s', async (name, file) => {
      await agrees(`file ${name}`, new Uint8Array(readFileSync(file)), {}, [undefined, 50]);
    }, 120_000);
  });
});
