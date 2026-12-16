import * as io from '@b32nio/spindle-io/xlsx';
import { book, rowOf } from '../../../io/src/xlsx/worker/stream-support';
import { channelWorker } from '../../../io/src/xlsx/worker/test-support';
import { modelDigest } from '../test-support/model-digest';
import { WorkbookImpl } from '../workbook';
import { importFromXlsx, type ImportFromXlsxOptions } from './xlsx';
import { importWorkerHooks } from './xlsx-import-worker';
import { HOLD_CELLS } from './xlsx-internal';

// A plain sheet with a very large number of formulas that use a defined name. The cells that need the name resolved (the legacy formulas of a file written before names were
// stored in the cell) are collected as the sheet is made and applied after it, and V8 refuses to call a function with more than about 125,000 arguments, so the collection must not
// be spread into one call. 126,000 is just above that limit (Node 24 refuses a call with 126,000 arguments, not with 125,000); the three opens take about 25 seconds.
const FORMULAS = 126_000;

const named = async (): Promise<Uint8Array> => {
  let data = '';
  for (let r = 1; r <= FORMULAS; r++) data += rowOf(r, ...(r <= 5 ? [`<c r="A${r}"><v>${r}</v></c>`] : []), `<c r="B${r}"><f>Col*2</f><v>2</v></c>`);
  return book({ sheets: [{ data }], names: '<definedName name="Col">S1!$A$1:$A$5</definedName>' });
};

const open = async (bytes: Uint8Array, mode: 'calling' | 'streamed' | 'held'): Promise<WorkbookImpl> => {
  const wb = new WorkbookImpl('w', 'W');
  const worker = mode === 'calling' ? {} : { createWorker: () => channelWorker((port) => io.serveImport(port, importWorkerHooks(io))), transferBytes: true };
  await importFromXlsx(bytes.slice(), wb, { ...worker, ...(mode === 'held' ? { [HOLD_CELLS]: true } : {}), sliceMs: 0 } as ImportFromXlsxOptions);
  return wb;
};

describe(`a plain sheet of ${FORMULAS} formulas that use a defined name`, () => {
  it('opens in the worker as the cells arrive, held, and on the calling thread, to one model', async () => {
    const bytes = await named();
    const calling = await open(bytes, 'calling');
    const sheet = calling.getData().sheets[0];
    expect(Object.keys(sheet.cells ?? {}).length).toBe(FORMULAS + 5);
    const digest = modelDigest(calling);
    expect(modelDigest(await open(bytes, 'streamed'))).toBe(digest);
    expect(modelDigest(await open(bytes, 'held'))).toBe(digest);
  }, 120_000);
});
